from datetime import datetime
import os
try:
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False
try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib import colors as rl_colors
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle, Spacer, HRFlowable
    from reportlab.lib.units import cm
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus.flowables import KeepTogether
    PDF_AVAILABLE = True
except ImportError:
    PDF_AVAILABLE = False


def num_to_words_rus(n):
    if n < 0:
        return ""
    n = round(n, 2)
    rub = int(n)
    kop = int(round((n - rub) * 100))
    ones   = ["", "один", "два", "три", "четыре", "пять", "шесть", "семь", "восемь", "девять"]
    ones_f = ["", "одна", "две", "три", "четыре", "пять", "шесть", "семь", "восемь", "девять"]
    teens  = ["десять", "одиннадцать", "двенадцать", "тринадцать", "четырнадцать",
              "пятнадцать", "шестнадцать", "семнадцать", "восемнадцать", "девятнадцать"]
    tens   = ["", "", "двадцать", "тридцать", "сорок", "пятьдесят",
              "шестьдесят", "семьдесят", "восемьдесят", "девяносто"]
    hundreds = ["", "сто", "двести", "триста", "четыреста", "пятьсот",
                "шестьсот", "семьсот", "восемьсот", "девятьсот"]


    def triplet(val, gender="m"):
        h, rem = divmod(val, 100)
        t, o   = divmod(rem, 10)
        w = []
        if h:
            w.append(hundreds[h])
        if t == 1:
            w.append(teens[o])
        else:
            if t > 1:
                w.append(tens[t])
            if o:
                w.append(ones_f[o] if gender == "f" else ones[o])
        return " ".join(w).strip()
    res = []
    mil, rem = divmod(rub, 1_000_000)
    th, uni  = divmod(rem, 1000)
    if mil:
        res.append(f"{triplet(mil)} миллионов")
    if th:
        tw = triplet(th, "f")
        if th % 10 == 1 and th % 100 != 11:
            res.append(f"{tw} тысяча")
        elif 2 <= th % 10 <= 4 and (th % 100 < 10 or th % 100 >= 20):
            res.append(f"{tw} тысячи")
        else:
            res.append(f"{tw} тысяч")
    if uni or not res:
        uw = triplet(uni)
        if uni % 10 == 1 and uni % 100 != 11:
            res.append(f"{uw} рубль" if uw else "один рубль")
        elif 2 <= uni % 10 <= 4 and (uni % 100 < 10 or uni % 100 >= 20):
            res.append(f"{uw} рубля")
        else:
            res.append(f"{uw} рублей" if uw else "ноль рублей")
    if kop == 0:
        kw = "00 копеек"
    elif kop % 10 == 1 and kop % 100 != 11:
        kw = f"{kop:02d} копейка"
    elif 2 <= kop % 10 <= 4 and (kop % 100 < 10 or kop % 100 >= 20):
        kw = f"{kop:02d} копейки"
    else:
        kw = f"{kop:02d} копеек"
    return f"{' '.join(res)} {kw}"


def set_cell_border(cell, **kwargs):
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        edge_data = kwargs.get(edge)
        if edge_data:
            tag = OxmlElement(f'w:{edge}')
            for key, val in edge_data.items():
                tag.set(qn(f'w:{key}'), val)
            tcBorders.append(tag)
    tcPr.append(tcBorders)


def set_cell_bg(cell, hex_color):
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd  = OxmlElement('w:shd')
    shd.set(qn('w:val'),   'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'),  hex_color.lstrip('#'))
    tcPr.append(shd)


def para_fmt(para, alignment=WD_ALIGN_PARAGRAPH.LEFT,
              space_before=0, space_after=0, line_spacing=None):
    pf = para.paragraph_format
    pf.alignment    = alignment
    pf.space_before = Pt(space_before)
    pf.space_after  = Pt(space_after)
    if line_spacing is not None:
        pf.line_spacing = Pt(line_spacing)
    return para


def add_run(para, text, bold=False, size=11, color=None, font_name="Times New Roman"):
    run            = para.add_run(text)
    run.bold       = bold
    run.font.size  = Pt(size)
    run.font.name  = font_name
    if color:
        run.font.color.rgb = RGBColor(color[0], color[1], color[2])
    return run


def export_docx(c, items, ta, va, tv, path):
    if not DOCX_AVAILABLE:
        import tkinter.messagebox as messagebox
        messagebox.showerror("Ошибка",
                             "Библиотека python-docx не установлена.\n"
                             "Выполните: pip install python-docx")
        return
    doc = Document()
    for sec in doc.sections:
        sec.top_margin    = Cm(2.0)
        sec.bottom_margin = Cm(2.0)
        sec.left_margin   = Cm(3.0)
        sec.right_margin  = Cm(1.5)
    FONT = "Times New Roman"


    def p(text="", bold=False, size=12, align=WD_ALIGN_PARAGRAPH.LEFT,
          space_before=0, space_after=6, italic=False, color=None):
        """Добавить абзац с одним run."""
        para = doc.add_paragraph()
        para.paragraph_format.alignment    = align
        para.paragraph_format.space_before = Pt(space_before)
        para.paragraph_format.space_after  = Pt(space_after)
        if text:
            run           = para.add_run(text)
            run.bold      = bold
            run.italic    = italic
            run.font.size = Pt(size)
            run.font.name = FONT
            if color:
                run.font.color.rgb = RGBColor(*color)
        return para


    def p2(parts, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=0, space_after=6):
        para = doc.add_paragraph()
        para.paragraph_format.alignment    = align
        para.paragraph_format.space_before = Pt(space_before)
        para.paragraph_format.space_after  = Pt(space_after)
        for text, bold, size, italic in parts:
            run           = para.add_run(text)
            run.bold      = bold
            run.italic    = italic
            run.font.size = Pt(size)
            run.font.name = FONT
        return para
    date_str          = c["created_at"].strftime("%d.%m.%Y")
    approved_date_str = c["approved_at"].strftime("%d.%m.%Y") if c["approved_at"] else date_str
    p(
        f"Приложение к договору поставки № {c['contract_number']}",
        bold=True, size=14,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        space_before=0, space_after=4,
    )
    p_line = doc.add_paragraph()
    p_line.paragraph_format.space_after = Pt(6)
    tab_stops = p_line.paragraph_format.tab_stops
    tab_stops.add_tab_stop(Cm(16.5), WD_ALIGN_PARAGRAPH.RIGHT)
    r_city = p_line.add_run("г. Орехово-Зуево")
    r_city.font.name = FONT
    r_city.font.size = Pt(12)
    p_line.add_run("\t")
    r_date = p_line.add_run(approved_date_str)
    r_date.font.name = FONT
    r_date.font.size = Pt(12)
    doc.add_paragraph().paragraph_format.space_after = Pt(6)
    cp_name = c["cp_name"] or "Контрагент"
    if c["contract_type"] == "purchase":
        seller_label = cp_name
        buyer_label  = "АО «НПП «Респиратор»"
        seller_role  = "Поставщик"
        buyer_role   = "Покупатель"
    else:
        seller_label = "АО «НПП «Респиратор»"
        buyer_label  = cp_name
        seller_role  = "Продавец"
        buyer_role   = "Покупатель"
    preamble = (
        f"{seller_label}, именуемое в дальнейшем «{seller_role}», с одной стороны, "
        f"и {buyer_label}, именуемое в дальнейшем «{buyer_role}», с другой стороны, "
        f"вместе именуемые «Стороны», заключили настоящий договор о нижеследующем:"
    )
    p(preamble, size=12, space_before=0, space_after=10)
    p("1. ПРЕДМЕТ ДОГОВОРА", bold=True, size=12, space_before=4, space_after=4)
    delivery_days = c.get("delivery_days") or "14 дней"
    payment_terms = c.get("payment_terms") or "100% предоплата"
    p(
        f"1.1. {seller_role} обязуется поставить {buyer_role} следующие товары "
        f"в срок {delivery_days} с момента подписания настоящего договора:",
        size=12, space_before=0, space_after=8,
    )
    col_headers = ["Наименование товара", "Ед. изм.", "Количество", "Цена за единицу", "Сумма"]
    col_widths = [Cm(7.5), Cm(1.8), Cm(2.5), Cm(3.2), Cm(3.2)]
    tbl = doc.add_table(rows=1, cols=5)
    tbl.style = "Table Grid"
    hdr_row = tbl.rows[0]
    hdr_row.height = Cm(1.0)
    for i, (htext, cw) in enumerate(zip(col_headers, col_widths)):
        cell = hdr_row.cells[i]
        cell.width = cw
        for para in cell.paragraphs:
            para.clear()
        par = cell.paragraphs[0]
        par.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        par.paragraph_format.space_before = Pt(2)
        par.paragraph_format.space_after = Pt(2)
        run = par.add_run(htext)
        run.bold = True
        run.font.name = FONT
        run.font.size = Pt(10)
    for idx, row_data in enumerate(items):
        name, qty, unit, price, amount = row_data
        data_row = tbl.add_row()
        vals = [
            str(name),
            str(unit),
            f"{float(qty):.3f}".rstrip('0').rstrip('.') if '.' in f"{float(qty):.3f}" else f"{float(qty):.0f}",
            f"{float(price):,.2f} руб.",
            f"{float(amount):,.2f} руб.",
        ]
        aligns = [
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.CENTER,
            WD_ALIGN_PARAGRAPH.CENTER,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
        ]
        for i, (val, aln) in enumerate(zip(vals, aligns)):
            cell = data_row.cells[i]
            cell.width = col_widths[i]
            for para in cell.paragraphs:
                para.clear()
            par = cell.paragraphs[0]
            par.paragraph_format.alignment = aln
            par.paragraph_format.space_before = Pt(2)
            par.paragraph_format.space_after = Pt(2)
            run = par.add_run(val)
            run.font.name = FONT
            run.font.size = Pt(10)
    row_sub = tbl.add_row()
    row_sub.cells[0].merge(row_sub.cells[3])
    p_sub = row_sub.cells[0].paragraphs[0]
    p_sub.clear()
    p_sub.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sub.paragraph_format.space_before = Pt(2)
    p_sub.paragraph_format.space_after = Pt(2)
    r_sub = p_sub.add_run("Итого без НДС:")
    r_sub.bold = True
    r_sub.font.name = FONT
    r_sub.font.size = Pt(10)
    p_sub4 = row_sub.cells[4].paragraphs[0]
    p_sub4.clear()
    p_sub4.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sub4.paragraph_format.space_before = Pt(2)
    p_sub4.paragraph_format.space_after = Pt(2)
    r_sub4 = p_sub4.add_run(f"{ta:,.2f} руб.")
    r_sub4.bold = True
    r_sub4.font.name = FONT
    r_sub4.font.size = Pt(10)
    row_vat = tbl.add_row()
    row_vat.cells[0].merge(row_vat.cells[3])
    p_vat = row_vat.cells[0].paragraphs[0]
    p_vat.clear()
    p_vat.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_vat.paragraph_format.space_before = Pt(2)
    p_vat.paragraph_format.space_after = Pt(2)
    r_vat = p_vat.add_run("НДС (20%):")
    r_vat.font.name = FONT
    r_vat.font.size = Pt(10)
    p_vat4 = row_vat.cells[4].paragraphs[0]
    p_vat4.clear()
    p_vat4.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_vat4.paragraph_format.space_before = Pt(2)
    p_vat4.paragraph_format.space_after = Pt(2)
    r_vat4 = p_vat4.add_run(f"{va:,.2f} руб.")
    r_vat4.font.name = FONT
    r_vat4.font.size = Pt(10)
    row_tot = tbl.add_row()
    row_tot.cells[0].merge(row_tot.cells[3])
    p_tot = row_tot.cells[0].paragraphs[0]
    p_tot.clear()
    p_tot.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_tot.paragraph_format.space_before = Pt(3)
    p_tot.paragraph_format.space_after = Pt(3)
    r_tot = p_tot.add_run("ИТОГО С НДС:")
    r_tot.bold = True
    r_tot.font.name = FONT
    r_tot.font.size = Pt(11)
    p_tot4 = row_tot.cells[4].paragraphs[0]
    p_tot4.clear()
    p_tot4.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_tot4.paragraph_format.space_before = Pt(3)
    p_tot4.paragraph_format.space_after = Pt(3)
    r_tot4 = p_tot4.add_run(f"{tv:,.2f} руб.")
    r_tot4.bold = True
    r_tot4.font.name = FONT
    r_tot4.font.size = Pt(11)
    doc.add_paragraph().paragraph_format.space_after = Pt(6)
    p("2. СТОИМОСТЬ И ПОРЯДОК ОПЛАТЫ", bold=True, size=12, space_before=4, space_after=4)
    words = num_to_words_rus(tv).capitalize()
    p2(
        [
            (f"2.1. Общая стоимость товаров по настоящему договору составляет ", False, 12, False),
            (f"{tv:,.2f} руб.", True, 12, False),
            (f" ({words}).", False, 12, False),
        ],
        space_before=0, space_after=6,
    )
    p(
        f"2.2. Условия оплаты: {payment_terms}.",
        size=12, space_before=0, space_after=10,
    )
    p("3. РЕКВИЗИТЫ КОНТРАГЕНТА", bold=True, size=12, space_before=4, space_after=4)
    inn_val  = c.get("inn")  or "—"
    kpp_val  = c.get("kpp")  or "—"
    addr_val = c.get("address") or "—"
    p(f"Наименование: {cp_name}", size=12, space_before=0, space_after=3)
    p(f"ИНН: {inn_val}   КПП: {kpp_val}", size=12, space_before=0, space_after=3)
    p(f"Адрес: {addr_val}", size=12, space_before=0, space_after=10)
    p("4. ЗАКЛЮЧИТЕЛЬНЫЕ ПОЛОЖЕНИЯ", bold=True, size=12, space_before=4, space_after=4)
    p(
        "4.1. Настоящий договор составлен в двух экземплярах, имеющих одинаковую "
        "юридическую силу, по одному для каждой из Сторон.",
        size=12, space_before=0, space_after=4,
    )
    p(
        "4.2. Все изменения и дополнения к настоящему договору действительны лишь "
        "при условии их оформления в письменном виде и подписания обеими Сторонами.",
        size=12, space_before=0, space_after=10,
    )
    p("ПОДПИСИ СТОРОН", bold=True, size=12,
      align=WD_ALIGN_PARAGRAPH.CENTER, space_before=8, space_after=10)
    sig_table = doc.add_table(rows=1, cols=2)
    sig_table.style = "Table Grid"
    tbl = sig_table._tbl
    tblPr = tbl.tblPr
    if tblPr is None:
        tblPr = OxmlElement('w:tblPr')
        tbl.insert(0, tblPr)
    tblBorders = OxmlElement('w:tblBorders')
    for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'nil')
        border.set(qn('w:sz'), '0')
        border.set(qn('w:space'), '0')
        border.set(qn('w:color'), 'auto')
        tblBorders.append(border)
    tblPr.append(tblBorders)
    sig_l = sig_table.rows[0].cells[0]
    sig_r = sig_table.rows[0].cells[1]


    def clear_cell_borders(cell):
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcBorders = OxmlElement('w:tcBorders')
        for border_name in ['top', 'left', 'bottom', 'right']:
            border = OxmlElement(f'w:{border_name}')
            border.set(qn('w:val'), 'nil')
            border.set(qn('w:sz'), '0')
            border.set(qn('w:space'), '0')
            border.set(qn('w:color'), 'auto')
            tcBorders.append(border)
        tcPr.append(tcBorders)
    clear_cell_borders(sig_l)
    clear_cell_borders(sig_r)


    def sig_block(cell, role_name, org_name):
        for para in cell.paragraphs:
            para.clear()


        def ap(text="", bold=False, size=11, align=WD_ALIGN_PARAGRAPH.LEFT, space_after=4):
            p = cell.add_paragraph()
            p.paragraph_format.alignment = align
            p.paragraph_format.space_after = Pt(space_after)
            if text:
                r = p.add_run(text)
                r.bold = bold
                r.font.name = FONT
                r.font.size = Pt(size)
            return p
        ap(role_name, bold=True, size=12, space_after=4)
        ap(org_name, bold=False, size=11, space_after=20)
        p_line = cell.add_paragraph()
        p_line.paragraph_format.space_after = Pt(4)
        run_line = p_line.add_run("_" * 28 + "  /________________/")
        run_line.font.name = FONT
        run_line.font.size = Pt(11)
        ap("М.П.", bold=False, size=10, space_after=4)
        ap("Дата: ___________________", bold=False, size=10, space_after=4)
    sig_block(sig_l, seller_role, seller_label)
    sig_block(sig_r, buyer_role, buyer_label)
    doc.save(path)


def export_pdf(c, items, ta, va, tv, path):
    if not PDF_AVAILABLE:
        import tkinter.messagebox as messagebox
        messagebox.showerror("Ошибка",
                             "Библиотека reportlab не установлена.\n"
                             "Выполните: pip install reportlab")
        return
    base_font      = "Helvetica"
    base_font_bold = "Helvetica-Bold"
    try:
        win_fonts = os.path.join(os.environ.get("WINDIR", "C:\\Windows"), "Fonts")
        for fname, fpath in [
            ("TimesRus",     os.path.join(win_fonts, "times.ttf")),
            ("TimesRusBold", os.path.join(win_fonts, "timesbd.ttf")),
        ]:
            if os.path.exists(fpath):
                pdfmetrics.registerFont(TTFont(fname, fpath))
        if os.path.exists(os.path.join(win_fonts, "times.ttf")):
            base_font      = "TimesRus"
            base_font_bold = "TimesRusBold" if os.path.exists(
                os.path.join(win_fonts, "timesbd.ttf")) else "TimesRus"
    except Exception:
        pass
    doc = SimpleDocTemplate(
        path, pagesize=A4,
        leftMargin=3.0 * cm, rightMargin=1.5 * cm,
        topMargin=2.0 * cm, bottomMargin=2.0 * cm,
    )


    def ps(name="", size=11, bold=False, align=0, leading=None,
           space_before=0, space_after=4, color=rl_colors.black, italic=False):
        fn = base_font_bold if bold else base_font
        return ParagraphStyle(
            name,
            fontName       = fn,
            fontSize       = size,
            leading        = leading or size * 1.3,
            spaceBefore    = space_before,
            spaceAfter     = space_after,
            alignment      = align,
            textColor      = color,
        )
    story = []
    PAGE_W = A4[0] - 3.0 * cm - 1.5 * cm
    date_str          = c["created_at"].strftime("%d.%m.%Y")
    approved_date_str = c["approved_at"].strftime("%d.%m.%Y") if c["approved_at"] else date_str
    story.append(Paragraph(
        f"Приложение к договору поставки № {c['contract_number']}",
        ps("h1", size=15, bold=True, align=1, space_after=2),
    ))
    city_date_data = [[
        Paragraph("г. Орехово-Зуево", ps("city", size=11, space_after=0)),
        Paragraph(approved_date_str, ps("dright", size=11, align=2, space_after=0)),
    ]]
    city_date_tbl = Table(city_date_data, colWidths=[PAGE_W / 2, PAGE_W / 2])
    city_date_tbl.setStyle(TableStyle([
        ("LEFTPADDING",  (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING",   (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING",(0, 0), (-1, -1), 0),
    ]))
    story.append(city_date_tbl)
    story.append(Spacer(1, 0.5 * cm))
    cp_name = c["cp_name"] or "Контрагент"
    if c["contract_type"] == "purchase":
        seller_label = cp_name
        buyer_label  = "АО «НПП «Респиратор»"
        seller_role  = "Поставщик"
        buyer_role   = "Покупатель"
    else:
        seller_label = "АО «НПП «Респиратор»"
        buyer_label  = cp_name
        seller_role  = "Продавец"
        buyer_role   = "Покупатель"
    preamble = (
        f"{seller_label}, именуемое в дальнейшем «{seller_role}», с одной стороны, "
        f"и {buyer_label}, именуемое в дальнейшем «{buyer_role}», с другой стороны, "
        f"вместе именуемые «Стороны», заключили настоящий договор о нижеследующем:"
    )
    story.append(Paragraph(preamble, ps("pre", size=11, space_after=12)))
    story.append(Paragraph("1. ПРЕДМЕТ ДОГОВОРА",
                            ps("sec", size=12, bold=True, space_before=4, space_after=4)))
    delivery_days = c.get("delivery_days") or "14 дней"
    payment_terms = c.get("payment_terms") or "100% предоплата"
    story.append(Paragraph(
        f"1.1. {seller_role} обязуется поставить {buyer_role} следующие товары "
        f"в срок {delivery_days} с момента подписания настоящего договора:",
        ps("p1", size=11, space_after=8),
    ))
    BLACK = rl_colors.HexColor("#000000")
    WHITE = rl_colors.white
    GREY_LINE = rl_colors.HexColor("#CCCCCC")
    hdr_style = ps("th", size=9, bold=True, align=1, space_after=0, color=BLACK)
    cell_style_l = ps("tdl", size=9, align=0, space_after=0, color=BLACK)
    cell_style_c = ps("tdc", size=9, align=1, space_after=0, color=BLACK)
    cell_style_r = ps("tdr", size=9, align=2, space_after=0, color=BLACK)
    tot_l_style = ps("totl", size=10, bold=True, align=2, space_after=0, color=BLACK)
    tot_r_style = ps("totr", size=10, bold=True, align=2, space_after=0, color=BLACK)
    tot_final_style = ps("totfinal", size=11, bold=True, align=2, space_after=0, color=BLACK)
    col_w = [PAGE_W * 0.38, PAGE_W * 0.10, PAGE_W * 0.13, PAGE_W * 0.19, PAGE_W * 0.20]
    tbl_data = [[
        Paragraph("Наименование товара", hdr_style),
        Paragraph("Ед.\nизм.", hdr_style),
        Paragraph("Кол-во", hdr_style),
        Paragraph("Цена за единицу", hdr_style),
        Paragraph("Сумма", hdr_style),
    ]]
    for idx, row_data in enumerate(items):
        name, qty, unit, price, amount = row_data
        qty_str = (f"{float(qty):.3f}".rstrip('0').rstrip('.')
                   if '.' in f"{float(qty):.3f}" else f"{float(qty):.0f}")
        tbl_data.append([
            Paragraph(str(name), cell_style_l),
            Paragraph(str(unit), cell_style_c),
            Paragraph(qty_str, cell_style_c),
            Paragraph(f"{float(price):,.2f} руб.", cell_style_r),
            Paragraph(f"{float(amount):,.2f} руб.", cell_style_r),
        ])
    tbl_data.append([
        Paragraph("", cell_style_l),
        Paragraph("", cell_style_c),
        Paragraph("", cell_style_c),
        Paragraph("<b>Итого без НДС:</b>", tot_l_style),
        Paragraph(f"{ta:,.2f} руб.", tot_r_style),
    ])
    tbl_data.append([
        Paragraph("", cell_style_l),
        Paragraph("", cell_style_c),
        Paragraph("", cell_style_c),
        Paragraph("НДС (20%):", cell_style_r),
        Paragraph(f"{va:,.2f} руб.", cell_style_r),
    ])
    tbl_data.append([
        Paragraph("", cell_style_l),
        Paragraph("", cell_style_c),
        Paragraph("", cell_style_c),
        Paragraph("<b>ИТОГО С НДС:</b>", tot_final_style),
        Paragraph(f"<b>{tv:,.2f} руб.</b>", tot_final_style),
    ])
    n_items = len(items)
    total_rows = len(tbl_data)
    tbl = Table(tbl_data, colWidths=col_w, repeatRows=1)
    tbl_style_cmds = [
        ("BACKGROUND", (0, 0), (-1, 0), WHITE),
        ("TEXTCOLOR", (0, 0), (-1, 0), BLACK),
        ("FONTNAME", (0, 0), (-1, 0), base_font_bold),
        ("FONTSIZE", (0, 0), (-1, 0), 9),
        ("ALIGN", (0, 0), (-1, 0), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.5, GREY_LINE),
        ("FONTNAME", (0, 1), (-1, n_items), base_font),
        ("FONTSIZE", (0, 1), (-1, n_items), 9),
        ("BACKGROUND", (0, 1), (-1, n_items), WHITE),
        ("TEXTCOLOR", (0, 1), (-1, n_items), BLACK),
        ("BACKGROUND", (0, n_items + 1), (-1, total_rows - 1), WHITE),
        ("TEXTCOLOR", (0, n_items + 1), (-1, total_rows - 1), BLACK),
        ("FONTNAME", (0, n_items + 1), (-1, total_rows - 1), base_font_bold),
        ("FONTSIZE", (0, n_items + 1), (-1, total_rows - 1), 10),
        ("LINEABOVE", (0, n_items + 1), (-1, n_items + 1), 1, BLACK),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
    ]
    tbl.setStyle(TableStyle(tbl_style_cmds))
    story.append(tbl)
    story.append(Spacer(1, 0.5 * cm))
    story.append(Paragraph("2. СТОИМОСТЬ И ПОРЯДОК ОПЛАТЫ",
                            ps("sec2", size=12, bold=True, space_before=4, space_after=4)))
    words = num_to_words_rus(tv).capitalize()
    story.append(Paragraph(
        f"2.1. Общая стоимость товаров составляет <b>{tv:,.2f} руб.</b> ({words}).",
        ps("p21", size=11, space_after=6),
    ))
    story.append(Paragraph(
        f"2.2. Условия оплаты: {payment_terms}.",
        ps("p22", size=11, space_after=12),
    ))
    story.append(Paragraph("3. РЕКВИЗИТЫ КОНТРАГЕНТА",
                            ps("sec3", size=12, bold=True, space_before=4, space_after=4)))
    inn_val  = c.get("inn")  or "—"
    kpp_val  = c.get("kpp")  or "—"
    addr_val = c.get("address") or "—"
    for line in [
        f"Наименование: {cp_name}",
        f"ИНН: {inn_val}   КПП: {kpp_val}",
        f"Адрес: {addr_val}",
    ]:
        story.append(Paragraph(line, ps("req", size=11, space_after=3)))
    story.append(Spacer(1, 0.4 * cm))
    story.append(Paragraph("4. ЗАКЛЮЧИТЕЛЬНЫЕ ПОЛОЖЕНИЯ",
                            ps("sec4", size=12, bold=True, space_before=4, space_after=4)))
    story.append(Paragraph(
        "4.1. Настоящий договор составлен в двух экземплярах, имеющих одинаковую "
        "юридическую силу, по одному для каждой из Сторон.",
        ps("p41", size=11, space_after=4),
    ))
    story.append(Paragraph(
        "4.2. Все изменения и дополнения к настоящему договору действительны лишь "
        "при условии их оформления в письменном виде и подписания обеими Сторонами.",
        ps("p42", size=11, space_after=16),
    ))
    story.append(Paragraph(
        "ПОДПИСИ СТОРОН",
        ps("sigtitle", size=12, bold=True, align=1, space_before=8, space_after=12),
    ))
    sig_style     = ps("sig",  size=11, space_after=3)
    sig_sub_style = ps("sigs", size=10, space_after=3)
    line_style    = ps("line", size=11, space_after=8)


    def sig_col(role_name, org_name):
        return [
            Paragraph(f"<b>{role_name}</b>", sig_style),
            Paragraph(org_name, sig_sub_style),
            Spacer(1, 0.6 * cm),
            Paragraph("__________________________________", line_style),
            Paragraph("(подпись)        (Ф.И.О.)", sig_sub_style),
            Spacer(1, 0.3 * cm),
            Paragraph("М.П.", sig_sub_style),
            Paragraph("Дата: ______________________", sig_sub_style),
        ]
    sig_data = [[sig_col(seller_role, seller_label),
                 sig_col(buyer_role,  buyer_label)]]
    sig_tbl = Table(sig_data, colWidths=[PAGE_W / 2 - 0.5 * cm,
                                         PAGE_W / 2 - 0.5 * cm])
    sig_tbl.setStyle(TableStyle([
        ("VALIGN",        (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING",   (0, 0), (-1, -1), 0),
        ("RIGHTPADDING",  (0, 0), (-1, -1), 6),
        ("TOPPADDING",    (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
    ]))
    story.append(sig_tbl)
    story.append(Spacer(1, 0.6 * cm))
    story.append(HRFlowable(width="100%", thickness=0.5,
                            color=rl_colors.HexColor("#AAAAAA"), spaceAfter=4))
    doc.build(story)
