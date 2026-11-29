# -*- coding: utf-8 -*-
"""build_technical_report.py

Генерирует итоговый научно-технический отчёт Этапа 1 НИР в структуре и оформлении
ГОСТ 7.32-2017 «Отчёт о научно-исследовательской работе»:
  - Титульный лист, Список исполнителей (формат ГОСТ), Реферат с объёмными данными,
    Содержание с фактическими номерами страниц (двухпроходная сборка через Word COM),
    Термины/сокращения, Введение (вкл. степень разработанности и научную новизну);
  - Разделы 1–6 (частоты, 4 варианта массы + hold-out CV 15/8 и душевой контроль,
    обоснование графа ИАС/Геопортал/OSM и OD-матрица, математическая постановка S0–S5,
    факторный план 2×2, глобальный LP-оптимум S5_opt и optimality gap, оценка
    неопределённости Монте-Карло N=1000, расширенные метрики времени/рейсов/стоимости/CO2/
    сезонности, анализ 5 карт Э1-К01..К05 в порядке текст->рисунок->подпись, сверка с ТСОО,
    обсуждение результатов, паспорт качества ГОСТ Р 57773-2017);
  - Заключение, Список использованных источников (20 научных и нормативных позиций),
    Приложения А–Е (в т. ч. Приложение Д в табличном виде по ГОСТ).

Запуск (python с python-docx, pandas):
  python build_technical_report.py
"""
import html
import os
import sys
from pathlib import Path
import pandas as pd
import docx
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

REPO_ROOT = Path(__file__).resolve().parents[2]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))
from config import ANALYSIS_DIR, MAPS_DIR, REPO_ROOT as CFG_ROOT  # noqa: E402

AN = str(ANALYSIS_DIR)
MAPS = str(MAPS_DIR)
OUT_DOCX = str(CFG_ROOT / "01_Этап_1_Сценарная_логистика" / "Отчет_НИР_Этап_1_ГОСТ_7_32_2017.docx")


def fmt_int(v):
    if pd.isna(v):
        return "—"
    return f"{int(round(float(v))):,}".replace(",", " ")


def fmt_dec(v, d=2):
    if pd.isna(v):
        return "—"
    return f"{float(v):,.{d}f}".replace(",", " ").replace(".", ",")


def add_page_number_header(section):
    """Верхний колонтитул с номером страницы по центру (ГОСТ 7.32-2017, со 2-й стр.)."""
    section.different_first_page_header_footer = True
    hdr = section.header
    p = hdr.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:hAnsi"), "Times New Roman")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "24")
    rPr.append(rFonts)
    rPr.append(sz)
    r.append(rPr)
    t = OxmlElement("w:t")
    t.text = "1"
    r.append(t)
    fld.append(r)
    p._p.append(fld)


def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def add_table(doc, headers, rows, right_align_cols=None, col_widths=None, font_pt=9.5, caption=None):
    if caption:
        if not hasattr(doc, "_captioned_tables"):
            doc._captioned_tables = []
        doc._captioned_tables.append(caption)
        pc = doc.add_paragraph()
        pc.paragraph_format.first_line_indent = Cm(0)
        pc.paragraph_format.space_before = Pt(6)
        pc.paragraph_format.space_after = Pt(2)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(caption)
        rc.font.name = "Times New Roman"
        rc.font.size = Pt(12)
        rc.bold = True

    right_align_cols = set(right_align_cols or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.style = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER

    hdr_cells = tbl.rows[0].cells
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))

    for j, h in enumerate(headers):
        c = hdr_cells[j]
        set_cell_shading(c, "1F4E79")
        set_cell_margins(c, top=65, bottom=65, left=80, right=80)
        p = c.paragraphs[0]
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.05
        if j in right_align_cols:
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(str(h))
        r.bold = True
        r.font.size = Pt(font_pt)
        r.font.color.rgb = RGBColor(255, 255, 255)
        r.font.name = "Times New Roman"

    for i, row in enumerate(rows):
        cells = tbl.rows[i + 1].cells
        bg = "F4F7FA" if i % 2 == 1 else None
        first_s = str(row[0])
        is_total = (
            first_s.startswith("Итого")
            or first_s.startswith("Всего")
            or first_s.startswith("Сумма")
            or first_s.startswith("S5_opt")
        )
        for j, val in enumerate(row):
            c = cells[j]
            if is_total:
                set_cell_shading(c, "E2E8F0")
            elif bg:
                set_cell_shading(c, bg)
            set_cell_margins(c, top=45, bottom=45, left=80, right=80)
            p = c.paragraphs[0]
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.05
            if j in right_align_cols:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            r = p.add_run(str(val))
            r.font.size = Pt(font_pt)
            r.font.name = "Times New Roman"
            if is_total:
                r.bold = True

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Cm(w)

    sp = doc.add_paragraph()
    sp.paragraph_format.first_line_indent = Cm(0)
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    return tbl


def add_p(doc, text, bold_prefix=None, space_after=6, indent=True, align=WD_ALIGN_PARAGRAPH.JUSTIFY, size=14):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.first_line_indent = Cm(1.25) if indent else Cm(0)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.5
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.bold = True
        rb.font.name = "Times New Roman"
        rb.font.size = Pt(size)
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(size)
    return p


M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _mr(text, plain=False):
    rpr = f'<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>'
    mpr = "<m:rPr><m:sty m:val=\"p\"/></m:rPr>" if plain else ""
    return f'<m:r>{mpr}{rpr}<m:t xml:space="preserve">{html.escape(str(text))}</m:t></m:r>'


def _msub(base_xml, sub_xml):
    return f"<m:sSub><m:e>{base_xml}</m:e><m:sub>{sub_xml}</m:sub></m:sSub>"


def _msup(base_xml, sup_xml):
    return f"<m:sSup><m:e>{base_xml}</m:e><m:sup>{sup_xml}</m:sup></m:sSup>"


def _mssub(base_xml, sub_xml, sup_xml):
    return f"<m:sSubSup><m:e>{base_xml}</m:e><m:sub>{sub_xml}</m:sub><m:sup>{sup_xml}</m:sup></m:sSubSup>"


def _mnary(chr_sym, sub_xml, sup_xml, body_xml):
    sup_tag = f"<m:sup>{sup_xml}</m:sup>" if sup_xml else "<m:sup/>"
    return (
        f'<m:nary><m:naryPr><m:chr m:val="{chr_sym}"/><m:limLoc m:val="undOvr"/></m:naryPr>'
        f"<m:sub>{sub_xml}</m:sub>{sup_tag}<m:e>{body_xml}</m:e></m:nary>"
    )


def _mdelim(body_xml, beg="(", end=")"):
    return (
        f'<m:d><m:dPr><m:begChr m:val="{beg}"/><m:endChr m:val="{end}"/></m:dPr>'
        f"<m:e>{body_xml}</m:e></m:d>"
    )


def add_omml_formula(doc, omml_inner_xml, eq_num):
    """Центрированная нативная формула Word OMML (<m:oMath>) с правым номером (ГОСТ 7.32-2017)."""
    tbl = doc.add_table(rows=1, cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tblPr = tbl._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>'
        '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        "</w:tblBorders>"
    )
    tblPr.append(borders)
    widths = [1.5, 13.5, 1.5]
    for j, w in enumerate(widths):
        c = tbl.rows[0].cells[j]
        c.width = Cm(w)
        set_cell_margins(c, top=30, bottom=30, left=20, right=20)
        p = c.paragraphs[0]
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4)
        if j == 1:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            omath = parse_xml(
                f'<m:oMathPara xmlns:m="{M_NS}" xmlns:w="{W_NS}">'
                f'<m:oMath>{omml_inner_xml}</m:oMath></m:oMathPara>'
            )
            p._p.append(omath)
        elif j == 2:
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            rn = p.add_run(f"({eq_num})")
            rn.font.name = "Times New Roman"
            rn.font.size = Pt(14)
    return tbl


def add_b(doc, text, bold_prefix=None):
    p = doc.add_paragraph(style="List Bullet")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.5
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.bold = True
        rb.font.name = "Times New Roman"
        rb.font.size = Pt(14)
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(14)
    return p


def _add_bookmark(paragraph, bk_id, bk_name):
    p_pr = paragraph._p
    bs = OxmlElement("w:bookmarkStart")
    bs.set(qn("w:id"), str(bk_id))
    bs.set(qn("w:name"), bk_name)
    be = OxmlElement("w:bookmarkEnd")
    be.set(qn("w:id"), str(bk_id))
    p_pr.insert(0, bs)
    p_pr.append(be)


def _add_pageref_field(paragraph, bk_name, cached_text):
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), f" PAGEREF {bk_name} \\h ")
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:hAnsi"), "Times New Roman")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "21")
    rPr.append(rFonts)
    rPr.append(sz)
    r.append(rPr)
    t = OxmlElement("w:t")
    t.text = str(cached_text)
    r.append(t)
    fld.append(r)
    paragraph._p.append(fld)


def add_struct_heading(doc, text, page_break=True, tracked=None):
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(12)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text.upper())
    r.bold = True
    r.font.name = "Times New Roman"
    r.font.size = Pt(14)
    if tracked is not None:
        tracked.append(text.upper())
        idx = len(tracked)
        _add_bookmark(p, idx, f"sec_{idx}")
    return p


def add_h(doc, text, level=1, page_break=False, tracked=None):
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(1.25) if level >= 2 else Cm(0)
    p.paragraph_format.space_before = Pt(14 if level == 1 else 10)
    p.paragraph_format.space_after = Pt(8 if level == 1 else 6)
    p.paragraph_format.keep_with_next = True
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run(text)
    r.bold = True
    r.font.name = "Times New Roman"
    r.font.size = Pt(14 if level == 1 else (13 if level == 2 else 12.5))
    if tracked is not None:
        tracked.append(text)
        idx = len(tracked)
        _add_bookmark(p, idx, f"sec_{idx}")
    return p


def build_doc(page_map=None, total_pages=None, n_tables_exact=None):
    df_stream = pd.read_csv(os.path.join(AN, "A3_by_stream.csv"))
    df_sched = pd.read_csv(os.path.join(AN, "A3_by_schedule.csv"))
    df_mo = pd.read_csv(os.path.join(AN, "A3_final_by_mo.csv"))
    df_freq = pd.read_csv(os.path.join(AN, "A3_freq_status.csv"))
    df_ref = pd.read_csv(os.path.join(AN, "reference_official_by_mo.csv"))
    df_reg = pd.read_csv(os.path.join(AN, "scenario_register.csv"))
    df_fac_sc = pd.read_csv(os.path.join(AN, "facility_load_summary.csv"))
    df_mo_sc = pd.read_csv(os.path.join(AN, "municipality_summary.csv"))
    df_np_all = pd.read_csv(os.path.join(AN, "np_mass_model.csv"))
    df_tsoo = pd.read_csv(os.path.join(AN, "tsoo_vs_model_comparison.csv"))
    df_audit46 = pd.read_csv(os.path.join(AN, "A4_facilities_46_audit.csv"))

    df_cv = pd.read_csv(os.path.join(AN, "A5_cv_summary.csv"))
    df_fact = pd.read_csv(os.path.join(AN, "A5_factorial_2x2_and_milp.csv"))
    df_eff = pd.read_csv(os.path.join(AN, "A5_factorial_effects_2x2.csv"))
    df_mc = pd.read_csv(os.path.join(AN, "A5_montecarlo_uncertainty.csv"))
    df_pair = pd.read_csv(os.path.join(AN, "A5_paired_S2_vs_S4.csv"))
    df_ov = pd.read_csv(os.path.join(AN, "A5_facility_overload_probs.csv"))
    df_ext = pd.read_csv(os.path.join(AN, "A5_extended_metrics_time_cost_co2.csv"))
    df_sens = pd.read_csv(os.path.join(AN, "A5_cost_sensitivity.csv"))
    df_fac_a5 = pd.read_csv(os.path.join(AN, "A5_S1cap_S5opt_facility_loads.csv"))
    df_mo_a5 = pd.read_csv(os.path.join(AN, "A5_new_scenarios_by_mo.csv"))

    doc = docx.Document()
    doc._captioned_tables = []
    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.top_margin = Cm(2.0)
        sec.bottom_margin = Cm(2.0)
        sec.left_margin = Cm(3.0)
        sec.right_margin = Cm(1.5)
        add_page_number_header(sec)

    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.font.size = Pt(14)

    tracked_headings = []
    n_sources = 20
    n_apps = 6
    n_figs = 5

    # =========================================================================
    # ТИТУЛЬНЫЙ ЛИСТ (ГОСТ 7.32-2017)
    # =========================================================================
    add_p(doc, "НАУЧНО-ИССЛЕДОВАТЕЛЬСКАЯ РАБОТА", indent=False, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4, size=14)
    add_p(doc, "«Пространственное моделирование, предварительная оценка инфраструктуры и проектирование картографического сервиса обращения с твёрдыми коммунальными отходами в Архангельской области»", indent=False, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=20, size=14)

    p_etap = doc.add_paragraph()
    p_etap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_etap.paragraph_format.space_before = Pt(24)
    p_etap.paragraph_format.space_after = Pt(10)
    r_o = p_etap.add_run("ОТЧЁТ О НАУЧНО-ИССЛЕДОВАТЕЛЬСКОЙ РАБОТЕ\n")
    r_o.bold = True
    r_o.font.name = "Times New Roman"
    r_o.font.size = Pt(16)
    r_t = p_etap.add_run("ЭТАП 1. «СЦЕНАРНАЯ ЛОГИСТИКА ТКО»\n(расчётный год — 2026)")
    r_t.bold = True
    r_t.font.name = "Times New Roman"
    r_t.font.size = Pt(14)

    add_p(doc, "(заключительный по Этапу 1)", indent=False, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=36, size=14)

    add_table(
        doc,
        ["Реквизит утверждения", "Сведения (заполнить при подписании бумажной копии)"],
        [
            ["Заказчик", "ГАУ Архангельской области [полное юр. наименование, договор № ___ от ___]"],
            ["Организация-исполнитель", "[Наименование организации / подразделения]"],
            ["Руководитель НИР / владелец данных", "[Ф.И.О., должность] _____________________ «___» __________ 2026 г."],
            ["Ответственный исполнитель", "[Ф.И.О., должность] _____________________ «___» __________ 2026 г."],
            ["Дата выпуска электронной редакции", "29 ноября 2026 г. (редакция v1.0.2-stage1: полные LP1/LP2, 2×2 ANOVA, парный МК)"],
        ],
        col_widths=[6.0, 10.5],
        font_pt=10.5,
    )
    add_p(doc, "\n\nАрхангельск — 2026", indent=False, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=0, size=14)

    # =========================================================================
    # СПИСОК ИСПОЛНИТЕЛЕЙ (ГОСТ 7.32-2017)
    # =========================================================================
    add_struct_heading(doc, "Список исполнителей")
    add_table(
        doc,
        ["Должность, учёная степень / роль", "Ф.И.О., подпись, дата", "Выполненные разделы и работы по Этапу 1"],
        [
            ["Руководитель проекта, постановщик задачи", "[Ф.И.О.]\n__________\n«___» ______ 2026", "Постановка целей НИР, визуальная верификация 46 ОИ на спутниковых снимках (уточнение Верхней Тоймы, статусов Савинского и Североонежска), приёмка карт и сценариев."],
            ["Ответственный исполнитель, ГИС-аналитик и разработчик математических моделей", "[Ф.И.О.]\n__________\n«___» ______ 2026", "Разработка пайплайна 01–03, 05–20 и А1–А5; восстановление частот 2026 г.; калибровка и out-of-sample проверка массы; очистка графа Геопортала; матрица OD (372 441 пара); расчёт S0–S5, 2×2 ANOVA, LP и Монте-Карло; карты Э1-К01–К05 и паспорт качества."],
        ],
        col_widths=[4.4, 3.6, 8.5],
        font_pt=10,
    )

    # =========================================================================
    # РЕФЕРАТ (ГОСТ 7.32-2017)
    # =========================================================================
    add_struct_heading(doc, "Реферат")
    pages_str = str(total_pages) if total_pages else "67"
    n_tbl_str = str(n_tables_exact) if n_tables_exact else "33"
    add_p(
        doc,
        f"Отчёт {pages_str} с., {n_figs} рис., {n_tbl_str} табл., {n_sources} источн., {n_apps} прил.",
        indent=False,
        bold_prefix="Сведения об объёме отчёта: ",
    )
    add_p(
        doc,
        "твёрдые коммунальные отходы (ТКО), ФГИС УТКО, места накопления отходов (МНО), "
        "bottom-up моделирование, калибровка и кросс-валидация, дорожный граф, матрица сетевых расстояний (OD), "
        "факторный план, линейное программирование (LP), оценка неопределённости Монте-Карло, "
        "территориальная схема обращения с отходами (ТСОО), Архангельская область.",
        bold_prefix="Ключевые слова: ",
        indent=False,
    )
    add_p(
        doc,
        "Объект исследования — региональная логистическая система сбора, перегрузки, обработки и захоронения ТКО "
        "Архангельской области (13 010 потоковых записей в 9 995 уникальных МНО с откалиброванной массой 312 959,2 т/год "
        "по 23 МО и балансовым резервом 6 465,2 т по 3 отсутствующим в слое МО; 46 ОИ, из которых 44 допустимы к маршрутизации; "
        "очищенный дорожный граф Геопортала длиной 75 329,9 км и матрица OD объёмом 372 441 пара). "
        "Проведена независимая out-of-sample проверка (15/8 МО), показавшая устойчивую ранговую сходимость (r = 0,964–0,986) "
        "при средней ошибке MAPE = 43,5–49,8 % без поправки на полноту реестра, и независимая оценка г.о. Коряжмы через "
        "население и норматив (11 226 т против 11 761 т в реестре, −4,6 %). Поставлен факторный эксперимент 2×2 (главный эффект "
        "плеч +8,37 %, лимитов +9,07 %, отрицательное взаимодействие −204 975 т·км = −3,80 % к S0), решены задачи линейного "
        "программирования LP для 1-плечевой сети (S5_opt = 5 980 500 т·км; зазор S2 ≤ +0,0063 %), свободной 2-плечевой сети "
        "(S5_opt_2leg_free = 5 980 500 т·км) и 2-плечевой сети с обязательной сортировкой ≥ 79,2 тыс. т (S5_opt_2leg_sort = 6 180 272 т·км; "
        "цена сортировки +3,34 %, зазор S1_cap +2,41 %). Двухрежимным Монте-Карло (N = 1000) оценена внутриобластная дисперсия "
        "(±0,15–0,32 % в нормированном ансамбле model), априорная параметрическая неопределённость (±17,5 % в cal), парный перевес "
        "W(S2)−W(S4) = +4,55 % [4,52; 4,58] % и вероятности перегруза (P = 1,00 в model для Шипицыно, Мартаково, Онеги и Яренска). "
        "Сопоставлены время хода, рейсы, прямые затраты (с анализом чувствительности ставок), CO₂ и сезонность; даны 7 рекомендаций.",
        indent=False,
    )

    # =========================================================================
    # СОДЕРЖАНИЕ (С ТОЧНЫМИ НОМЕРАМИ СТРАНИЦ + ЖИВЫМИ ПОЛЯМИ PAGEREF)
    # =========================================================================
    add_struct_heading(doc, "Содержание")
    toc_keys = [
        ("ТЕРМИНЫ, ОПРЕДЕЛЕНИЯ И ПЕРЕЧЕНЬ СОКРАЩЕНИЙ", "Термины, определения и перечень сокращений"),
        ("ВВЕДЕНИЕ", "Введение (актуальность, обзор литературы, научная новизна)"),
        ("1. Исходные данные, аудит слоя Слияние_all и восстановление годовых частот вывоза за 2026 год", "1. Исходные данные и восстановление частот вывоза (2026 г.)"),
        ("2. Многовариантный расчёт массы ТКО, калибровка и независимая верификация", "2. Расчёт массы, калибровка, CV (15/8) и агрегация по НП"),
        ("3. Объекты инфраструктуры, обоснование выбора дорожного графа и матрица расстояний OD", "3. Инфраструктура (44 ОИ), сравнение графов и OD-матрица"),
        ("4. Сценарное моделирование, факторный план 2×2, LP-оптимум, Монте-Карло и карты Э1-К01–К05", "4. Математическая модель S0–S5, 2×2 ANOVA, МК и 5 карт"),
        ("5. Сравнение с Территориальной схемой (ТСОО), обсуждение и инженерные рекомендации", "5. Сравнение с ТСОО, обсуждение ограничений и 7 рекомендаций"),
        ("6. Паспорт качества пространственных данных (ГОСТ Р 57773-2017) и ограничения", "6. Паспорт качества данных (ГОСТ Р 57773-2017)"),
        ("ЗАКЛЮЧЕНИЕ", "Заключение"),
        ("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", "Список использованных источников (20 позиций)"),
        ("ПРИЛОЖЕНИЕ А. СВОДНЫЕ ПОКАЗАТЕЛИ ПО 26 МУНИЦИПАЛЬНЫМ ОБРАЗОВАНИЯМ", "Приложение А. Сводная таблица по 26 МО"),
        ("ПРИЛОЖЕНИЕ Б. ПОЛНЫЙ РЕЕСТР 46 ОБЪЕКТОВ ИНФРАСТРУКТУРЫ И ЗАГРУЗКИ ПО СЦЕНАРИЯМ", "Приложение Б. Полный реестр 46 объектов инфраструктуры"),
        ("ПРИЛОЖЕНИЕ В. ТОП-320 НАСЕЛЁННЫХ ПУНКТОВ ПО МОДЕЛЬНОЙ МАССЕ ТКО (2026 Г.)", "Приложение В. Топ-320 населённых пунктов"),
        ("ПРИЛОЖЕНИЕ Г. ПРОГРАММНЫЙ ПАЙПЛАЙН ВОСПРОИЗВЕДЕНИЯ РЕЗУЛЬТАТОВ (СКРИПТЫ 01–03, 05–20, А1–А5)", "Приложение Г. Программный пайплайн и конфигурация"),
        ("ПРИЛОЖЕНИЕ Д. ПРОТОКОЛ ШЕСТИ ПЕРЕКРЁСТНЫХ ПРОВЕРОК СЦЕНАРИЕВ S0–S4", "Приложение Д. Протокол 6 перекрёстных проверок (ГОСТ)"),
        ("ПРИЛОЖЕНИЕ Е. СВОДНАЯ МАТРИЦА «МО × СЦЕНАРИЙ» И ПЛАНОВЫЕ ПОТОКИ ТСОО (2026 Г.)", "Приложение Е. Матрица «МО × сценарий» (все сценарии) и ТСОО"),
    ]
    pm = page_map or {}
    toc_tbl = add_table(doc, ["Наименование структурного элемента / раздела", "Стр."], [[title, ""] for _, title in toc_keys], right_align_cols={1}, col_widths=[14.5, 2.0], font_pt=10.5)
    for row_idx, (key, _) in enumerate(toc_keys):
        cell_p = toc_tbl.rows[row_idx + 1].cells[1].paragraphs[0]
        cell_p.clear()
        _add_pageref_field(cell_p, f"sec_{row_idx + 1}", pm.get(key, "—"))
    add_p(doc, "Примечание: номера страниц в оглавлении связаны живыми полями Word PAGEREF и сверены эталонной выгрузкой PDF из Microsoft Word (Times New Roman 14 пт).", indent=False, space_after=6, size=10.5)

    # =========================================================================
    # ТЕРМИНЫ И СОКРАЩЕНИЯ
    # =========================================================================
    add_struct_heading(doc, "Термины, определения и перечень сокращений", tracked=tracked_headings)
    add_table(
        doc,
        ["Термин / сокращение", "Расшифровка и принятый в НИР смысл"],
        [
            ["ТКО", "Твёрдые коммунальные отходы (в модели — совокупность потоков СТКО, РТКО, КГО)."],
            ["СТКО / РТКО / КГО", "Совместное накопление ТКО (9 756 строк), раздельное накопление ТКО (1 157 строк), крупногабаритные отходы (2 097 строк)."],
            ["МНО / ОИ", "Место накопления отходов (9 995 уникальных точек) / объект инфраструктуры обращения с отходами (46 всего, 44 допустимых)."],
            ["МПС / МСК / МПК", "Мусороперегрузочная станция / мусоросортировочный комплекс / мусороперерабатывающий комбинат."],
            ["ТСОО / ФГИС УТКО", "Территориальная схема обращения с отходами / Федеральная государственная информационная система учёта ТКО."],
            ["OD-матрица", "Origin–Destination матрица сетевых расстояний, времени движения и грунтового пробега между МНО и ОИ."],
            ["detour_ratio", "Коэффициент извилистости: отношение кратчайшего сетевого пути по графу к геодезическому расстоянию (WGS 84)."],
            ["mass_cal_t / mass_model_t", "Неподгоняемая физическая оценка по нормативам (306 694 т) / откалиброванная по 23 МО модель (312 959,2 т)."],
            ["S5_opt / Optimality gap", "Эталонный глобальный минимум линейного программирования (HiGHS LP) при лимитах / относительный зазор эвристики S2."],
            ["CV (hold-out 15/8)", "Независимая перекрёстная проверка на отложенной выборке 8 муниципальных образований без подгонки весов на тесте."],
        ],
        col_widths=[4.8, 11.7],
        font_pt=10.0,
    )

    # =========================================================================
    # ВВЕДЕНИЕ + СТЕПЕНЬ РАЗРАБОТАННОСТИ + НАУЧНАЯ НОВИЗНА
    # =========================================================================
    add_struct_heading(doc, "Введение", tracked=tracked_headings)
    add_p(doc, "Актуальность научно-исследовательской работы определяется необходимостью перехода от декларативного расчёта потоков ТКО на уровне агрегированных административных зон к воспроизводимой геопространственной модели уровня контейнерных площадок (МНО) на топологически связной дорожной сети. Для Архангельской области, отличающейся огромной территориальной протяжённостью (6 зон UTM), доминированием грунтовых дорог (80,7 % без твёрдого покрытия, из них 62,2 % — труднопроезжие), островными и отрезанными речными переправами территориями, а также ограниченной остаточной вместимостью ряда полигонов, качество дорожного графа и корректность оценки неопределённости напрямую определяют надёжность управленческих решений.")
    add_p(doc, "Целью Этапа 1 «Сценарная логистика ТКО» является формирование проверенной пространственной базы МНО и ОИ, воспроизводимое восстановление годовых частот вывоза за 2026 год, калибровка и независимая верификация массы образования ТКО методом bottom-up, построение дорожного графа и OD-матрицы, постановка и сравнение сценариев S0–S5 (включая факторный план 2×2 и LP-оптимум) с анализом неопределённости методом Монте-Карло и сопоставление с действующей ТСОО.")

    add_h(doc, "0.1. Степень разработанности проблемы и научный контекст", level=2)
    add_p(doc, "Современная научная литература по логистике ТКО развивается на стыке исследования операций (задачи маршрутизации транспорта VRP и размещения-распределения Location-Allocation / CFLP) и геоинформационных систем. Согласно фундаментальному обзору Beliën et al. (2014) и последующему мета-анализу GIS-подходов Sulemana et al. (2018), транспортные расходы составляют от 60 до 80 % бюджета обращения с отходами, причём сочетание сетевого анализа ГИС с методами математического программирования позволяет сокращать пробег и затраты на 10–25 %. Практическая эффективность перераспределения контейнеров и маршрутов в ГИС с одновременным снижением расхода топлива и выбросов CO₂ доказана в работах Chalkias & Lasaridi (2009), Tavares et al. (2009) (учёт рельефа и удельного расхода), Sanjeevi & Shahabudeen (2015), Das & Bhattacharyya (2015) и Hannan et al. (2018). Влияние пространственной конфигурации точек сбора на зонирование регионов подробно исследовано в работе Ghiani et al. (2014). В отечественной литературе применительно к территориальным схемам и Арктической зоне РФ (Еремина и соавт., ППК «РЭО» и др.) подчёркиваются проблемы низкой плотности дорожной сети, сезонности (зимники, распутица) и дефицита весового контроля — что подтверждается и нашими данными по Архангельской области (весовой контроль фиксируется лишь на 33,3 % объектов ФГИС УТКО).")

    add_h(doc, "0.2. Научная новизна и строгие границы Этапа 1", level=2)
    add_p(doc, "Научная новизна Этапа 1 формулируется в проверяемом виде: (1) впервые для Архангельской области построена и открыто воспроизведена OD-матрица уровня контейнерных площадок (9 995 уникальных МНО, 372 441 достижимая пара «МНО — ОИ») на топологически очищенном официальном графе Геопортала (156 829 рёбер) с количественным доказательством непригодности ведомственного слоя road_vse_IAS.shp; (2) разделены калибровка по реестру МО и независимая out-of-sample проверка (15/8 МО) + душевой контроль для аномальных зон недоохвата; (3) впервые поставлен ортогональный факторный эксперимент 2×2 (главные эффекты +8,37 % и +9,07 %, отрицательное взаимодействие −3,80 %) и измерен зазор оптимальности жадных эвристик относительно глобальных LP-решений S5_opt (1-пл., gap ≤ +0,0063 %), S5_opt_2leg_free (совпадает с S5_opt по неравенству треугольника) и S5_opt_2leg_sort (2-пл.+сорт., цена сортировки +3,34 %, gap S1_cap +2,41 %); (4) впервые для региональной ТСОО приведена вероятностная оценка перегрузов методом Монте-Карло с парным сопоставлением сценариев.",)
    add_p(doc, "Строгие границы Этапа 1: пространственная автокорреляция (Moran’s I / LISA), типология территорий A–E, многокритериальная оценка новых площадок (MCDA), экономико-тарифный и перспективный (2028–2029 гг.) сценарии и визуальные макеты Figma отнесены ко Второму этапу НИР и в текущем документе только спланированы в соответствующих документах Этапа 2.")

    # =========================================================================
    # ГЛАВА 1. ИСХОДНЫЕ ДАННЫЕ И ВОССТАНОВЛЕНИЕ ЧАСТОТЫ
    # =========================================================================
    add_h(doc, "1. Исходные данные, аудит слоя Слияние_all и восстановление годовых частот вывоза за 2026 год", level=1, page_break=True, tracked=tracked_headings)
    add_h(doc, "1.1. Структура рабочего слоя и эволюция расчёта (26.11 → 28.11.2026)", level=2)
    add_p(doc, "Первичной пространственно-атрибутивной основой спроса является рабочий слой QGIS «Слияние_all» (GeoPackage), содержащий ровно 13 010 записей формата «одно МНО — один поток отходов»: совместное накопление ТКО (СТКО — 9 756 строк, суммарная ёмкость 18 251,93 м³), крупногабаритные отходы (КГО — 2 097 строк, 6 635,00 м³) и раздельное накопление ТКО (РТКО — 1 157 строк, 1 594,78 м³). Суммарная контейнерная ёмкость слоя Capacity_m3 составляет 26 481,71 м³. Составной ключ (Идентификатор, _Тип контейнера (бункера)) уникален (0 дублей). Поле Capacity_m3 уже аккумулирует сумму объёмов всех контейнеров данного потока на площадке — повторное умножение Capacity_m3 на число контейнеров исключено.")
    add_p(doc, "Сверка с федеральным справочным блоком ФГИС УТКО показала, что в рабочем слое учтён 23 301 контейнер из 29 604 (общее покрытие 78,7 %: СТКО — 78,9 %, РТКО — 96,2 %, КГО — 68,4 %). Полностью отсутствуют в «Слияние_all» три территории реестра МО: Пинежский МО (1 112 контейнеров в справочнике; 4 455,86 т и 17 354 чел. по реестру МО), Мезенский МО (220 контейнеров; 1 604,30 т и 6 959 чел.) и г.о. «Новая Земля» (405,05 т и 2 379 чел.). Они образуют балансовый резерв +6 465,2 т/год, учитываемый отдельно.")
    add_p(doc, "В промежуточной редакции отчёта от 26.11.2026 годовая частота вычислялась по прежним условным правилам («12 вывозов в год» для графиков «Ежедневно» и «По заявкам» вне 11 городов и ограничение «52» для прочих), что давало заниженную оценку 224 193,55 т/год (поле mno_mass_calculation, −29,56 % к отчёту РО 318 296,99 т). В итоговой редакции правила 12/52 отменены и заменены календарным расчётом на 2026 год.")

    add_h(doc, "1.2. Методика пятиэтапного восстановления годовой частоты (скрипты 06–09, 11)", level=2)
    add_p(doc, "Поле «_Итоговое количество вывозов» было очищено (кроме ручного исправления FID 136) и последовательно заполнено пятью модулями пайплайна в QGIS Python с проверкой QVariant.isNull() и журналированием изменённых FID (таблица 1.1). Распределение достоверности записей представлено в таблице 1.2.")

    add_table(
        doc,
        ["Этап (скрипт)", "Правило расчёта по календарю 2026 года", "Заполнено строк", "Присвоенный статус freq_status"],
        [
            ["Этап 1 (скрипт 06)", "«Вывоз не осуществляется» (54) и «Выбранные даты» без дат (155) → 0", "209", "ноль: подтверждён"],
            ["Этап 2 (скрипт 07)", "Пересечение периода с 2026 г.: «Ежедневно», «Каждую неделю», «Выбранные дни месяца»", "9 806", "определена (календарь)"],
            ["Этап 3 (скрипт 08)", "«По дням недели» с порядковой периодичностью (первый/второй/.../последний)", "354", "определена (календарь)"],
            ["Этап 4 (скрипт 09)", "Графики этапов 2–3 с вычетом совпавших дат из поля «_Исключенные даты»", "182", "определена (календарь)"],
            ["Этап 5 (скрипт 11)", "Вне 2026 г. → 0 (59); Чётные (5); ';' (9); цикл n/m (10); По заявкам → F=12 усл. (2 375)", "2 459", "по типам условности"],
            ["Итого по слою", "Полное заполнение 100 % записей (NULL = 0)", "13 010", "10 552 дост. + 2 458 усл./вне 2026"],
        ],
        right_align_cols={2},
        col_widths=[3.2, 8.1, 2.0, 3.2],
        font_pt=10,
        caption="Таблица 1.1 — Результаты пятиэтапного восстановления годовой частоты вывоза на 2026 год",
    )

    freq_rows = [[r["freq_status"], fmt_int(r["строк"]), fmt_dec(100 * r["строк"] / 13010, 2) + "%"] for _, r in df_freq.iterrows()]
    freq_rows.append(["Итого по 13 010 строкам", "13 010", "100,00%"])
    add_table(
        doc,
        ["Значение маркерного поля freq_status", "Строк", "Доля, %"],
        freq_rows,
        right_align_cols={1, 2},
        col_widths=[10.5, 3.0, 3.0],
        font_pt=10,
        caption="Таблица 1.2 — Распределение записей слоя по статусу достоверности годовой частоты",
    )

    add_h(doc, "1.3. Диагностика завышения массы при сыром календарном расчёте", level=2)
    add_p(doc, "Подстановка календарных частот 2026 года в старые коэффициенты (Kзап = 0,75; ρ = 0,22 т/м³ для ТКО и 0,60×0,15 для КГО) дала 575 241 т/год (mass_base_t) — в 1,81 раза выше факта РО 318 297 т. Главными драйверами завышения оказались не условные графики «По заявкам» (всего 6 104 т = 2,0 % в рабочей модели) и не единичные выбросы ёмкостей (максимум 32 м³, медиана 1,5 м³), а сочетание завышенной плотности (0,22 против региональных 0,14 т/м³) и «бумажных» ежедневных/трёхразовых графиков в сельских МО (Лешуконский, Вилегодский, Вельский). Попытка сгладить частоту степенной зависимостью M = c · Cap · F^α в скрипте A2 показала отсутствие улучшения при α < 1 из-за сильной разнонаправленности ошибок (от 0,10× в Коряжме до 4,51× в Лешуконском).")

    # =========================================================================
    # ГЛАВА 2. РАСЧЁТ МАССЫ, ЧЕСТНАЯ КАЛИБРОВКА И НЕЗАВИСИМАЯ ПРОВЕРКА
    # =========================================================================
    add_h(doc, "2. Многовариантный расчёт массы ТКО, калибровка и независимая верификация", level=1, page_break=True, tracked=tracked_headings)
    add_h(doc, "2.1. Официальные эталоны ФГИС УТКО и нормативы накопления", level=2)
    add_table(
        doc,
        ["Официальный источник ФГИС УТКО", "Уровень данных", "Контрольные показатели"],
        [
            ["Балансовые показатели по региональным операторам _годовые.xlsx", "РО, 2023–2025", "Образовано ТКО: 2023 г. — 305 736,15 т; 2024 г. — 286 040,31 т; 2025 г. — 318 296,99 т (захоронено 281 471,32 т)."],
            ["Балансовые показатели по субъекту РФ_факт годовые.xlsx", "Субъект РФ, 2023–2025", "2023 г. — 281 447,7 т; 2024 г. — 277 106,6 т; 2025 г. — 283 487,3 т (−11 % к отчёту РО)."],
            ["Общее/Выгрузка реестра МО.xlsx", "214 НП в 26 МО", "Сумма по 26 МО — 319 424,4 т (947 528 чел.); по 23 МО слоя — 312 959,2 т (920 836 чел.)."],
            ["Нормативы накопления ТКО/Выгрузка. Нормативы.xlsx", "ПП АО № 5п от 24.03.2022", "МКД: 378,9 кг / 2,75 м³ (0,138 т/м³) и 285,8 кг / 1,95 м³ (0,147 т/м³); ИЖД: 0,109–0,118 т/м³."],
        ],
        col_widths=[5.4, 3.6, 7.5],
        font_pt=10,
        caption="Таблица 2.1 — Официальные эталоны и нормативная плотность ТКО по Архангельской области",
    )

    add_h(doc, "2.2. Варианты расчёта массы и различие между физическим расчётом и калибровкой", level=2)
    add_p(doc, "В скрипте 10_calc_mass_scenarios.py вычислены 4 варианта массы (таблица 2.2). Необходимо строго разделять неподгоняемую физическую оценку mass_cal_t (ρ = 0,14; Kзап = 0,60; итог 306 694 т, отклонение −3,6 % от РО без подгонки по МО) и откалиброванное рабочее поле mass_model_t = mass_cal_t × mass_scale_mo (312 959,2 т по 23 МО). Поскольку коэффициент mass_scale_mo вычислен как отношение официального итога МО к сумме mass_cal_t в данном МО, равенство сумм mass_model_t и реестра МО является результатом калибровки (in-sample нормировки), а не доказательством независимой точности.")
    add_table(
        doc,
        ["Вариант / поле", "Параметры (Kзап × ρ) и правило", "Сумма по 23 МО, т", "Откл. от 318 297 т", "Методологический статус"],
        [
            ["mno_mass_calculation", "Устаревшие 12/52; КГО 0,40", "224 190", "−29,6 %", "Не использовать (история)"],
            ["mass_base_t (Вариант A)", "Календарь 2026; 0,75×0,22; КГО 0,60×0,15", "575 241", "+80,7 %", "Диагностика завышения параметров"],
            ["mass_cal_t (Вариант B)", "0,60×0,14 (ТКО); 0,60×0,15 (КГО); БЕЗ масштаба МО", "306 694", "−3,6 %", "Независимый физический расчёт и чувствительность"],
            ["mass_cal_cap_t (Вариант C)", "mass_cal_t с односторонним потолком МО", "268 047", "−15,8 %", "Консервативная нижняя граница"],
            ["mass_model_t (Вариант D)", "mass_cal_t × mass_scale_mo (калибровка по 23 МО)", "312 959,2", "−1,68 % (нет 3 МО)", "Рабочее поле (нормировано по реестру МО)"],
        ],
        right_align_cols={2, 3},
        col_widths=[3.4, 5.2, 2.2, 2.5, 3.2],
        font_pt=9.5,
        caption="Таблица 2.2 — Сопоставление вариантов расчёта массы ТКО и статуса калибровки",
    )

    add_h(doc, "2.2.1. Независимая проверка (hold-out CV 15/8, душевой норматив, ретро-прогноз и Коряжма)", level=2)
    add_p(doc, "Для преодоления замкнутости калибровки в модуле A5_scientific_validation_and_milp.py выполнены три независимые проверки: (1) случайная перекрёстная проверка hold-out (500 разбиений: обучение глобального коэффициента на 15 МО, проверка на 8 отложенных МО без подгонки весов на тесте); (2) душевая проверка (сравнение модельного и официального сбора на душу населения против 318 297 т / 947 528 чел. = 335,9 кг/чел·год и нормативов № 5п); (3) независимая оценка г.о. Коряжмы (где нехватка МНО вызвала экстремальный множитель scale = 18,15) через произведение численности населения (33 419 чел.) на региональный душевой показатель.")
    cv_rows = [
        [r["Выборка"], fmt_int(r["n_MO"]), fmt_dec(r["r_raw_cal"], 4), fmt_int(r["MAE_raw_t"]), fmt_dec(r["MAPE_raw_pct"], 1) + "%", fmt_int(r["CV_MAE_mean_t"]), fmt_int(r["CV_MAE_p95_t"]), fmt_dec(r["CV_MAPE_mean_pct"], 1) + "%", fmt_dec(r["CV_r_median"], 4)]
        for _, r in df_cv.iterrows()
    ]
    add_table(
        doc,
        ["Выборка", "МО", "r (сыр.)", "MAE (сыр.)", "MAPE (сыр.)", "CV MAE ср.", "CV MAE P95", "CV MAPE ср.", "CV r мед."],
        cv_rows,
        right_align_cols={1, 2, 3, 4, 5, 6, 7, 8},
        col_widths=[3.6, 1.0, 1.5, 1.8, 1.8, 1.8, 1.8, 1.7, 1.5],
        font_pt=8.5,
        caption="Таблица 2.3 — Результаты независимой отложенной кросс-валидации (500 разбиений 15 train / 8 test)",
    )
    add_p(doc, "Выводы независимой проверки принципиально важны и сформулированы без приукрашивания: ранговая согласованность модели mass_cal_t на отложенных выборках остаётся очень высокой (медианный r = 0,9642 по всем 23 МО и r = 0,9861 при исключении Коряжмы), однако средняя ошибка предсказания массы отдельного МО без локального масштабирования достигает MAPE = 43,5–49,8 % (CV MAE ≈ 3 979–4 039 т) вследствие расхождения между формальными реестровыми графиками в сёлах и неполнотой списка площадок в городах. В г.о. Коряжма по чистому контейнерному слою выходит лишь 648,2 т (19,4 кг/чел·год при нормативе 204–379 кг/чел), что доказывает неполноту выгрузки площадок; независимая оценка через население (33 419 чел. × 335,9 кг/чел) даёт 11 226,2 т/год — отличие от официального реестра МО (11 761,4 т) составляет всего −4,6 %. Таким образом, вывод о кратном резерве полигона Коряжмы подтверждён не искусственным коэффициентом 18,15, а независимым демографическим расчётом. На ретроспективном ряде 2023–2025 гг. (305,7 → 286,0 → 318,3 тыс. т/год, межгодовой разброс ±5,5 %) расчёт 2026 г. (319,4 тыс. т по 26 МО) полностью лежит в коридоре фактической статистики.")

    s_rows = [[r["поток"], fmt_int(r["строк"]), fmt_dec(r["ёмкость_м3"], 1), fmt_int(r["mass_base_t"]), fmt_int(r["mass_cal_t"]), fmt_int(r["mass_cal_cap_t"]), fmt_int(r["mass_model_t"])] for _, r in df_stream.iterrows()]
    s_rows.append(["Итого", fmt_int(df_stream["строк"].sum()), fmt_dec(df_stream["ёмкость_м3"].sum(), 1), fmt_int(df_stream["mass_base_t"].sum()), fmt_int(df_stream["mass_cal_t"].sum()), fmt_int(df_stream["mass_cal_cap_t"].sum()), fmt_dec(df_stream["mass_model_t"].sum(), 1)])
    add_table(doc, ["Поток", "Строк", "Ёмкость, м³", "base, т", "cal, т", "cap, т", "model, т"], s_rows, right_align_cols={1, 2, 3, 4, 5, 6}, col_widths=[2.5, 1.8, 2.2, 2.5, 2.5, 2.5, 2.5], font_pt=10, caption="Таблица 2.4 — Сводные результаты по потокам накопления ТКО")

    sc_rows = [[r["график"], fmt_int(r["строк"]), fmt_dec(r["ёмкость_м3"], 1), fmt_dec(r["F_среднее"], 1), fmt_int(r["mass_base_t"]), fmt_int(r["mass_cal_t"]), fmt_int(r["mass_model_t"])] for _, r in df_sched.iterrows()]
    add_table(doc, ["Вид графика вывоза", "Строк", "Ёмкость, м³", "Средн. F", "base, т", "cal, т", "model, т"], sc_rows, right_align_cols={1, 2, 3, 4, 5, 6}, col_widths=[4.6, 1.6, 2.1, 1.8, 2.1, 2.1, 2.2], font_pt=9.5, caption="Таблица 2.5 — Вклад различных графиков вывоза в суммарную массу")

    add_h(doc, "2.3. Пространственная агрегация по городам и населённым пунктам", level=2)
    add_p(doc, "Скриптами 12_aggregate_by_settlement.py и 13_create_settlement_points_layer.py выполнена пространственная привязка всех 13 010 строк к полигонам населённых пунктов области (naselennye_punkty_AO_11072026.geojson): 12 005 строк определены по точному попаданию (polygon_exact), 646 — в буфере 500 м, 358 — по нормализации текста, 1 — вне НП. Закрыты 76 из 77 ранее пустых названий. Вся модельная масса (312 959,2 т по слою; сумма округлённой таблицы НП np_mass_model.csv — 312 959,5 т) распределена между 1 112 точечными объектами НП (28 крупных центров дают 262 543,3 т = 83,9 %, в т. ч. Архангельск 114 231 т, Северодвинск 58 275 т, Котлас 19 834 т внутри городской черты и 22 947 т по г.о., Новодвинск 11 944 т, Коряжма 11 335 т).")

    # =========================================================================
    # ГЛАВА 3. ИНФРАСТРУКТУРА, ВЫБОР ДОРОЖНОГО ГРАФА И МАТРИЦА OD
    # =========================================================================
    add_h(doc, "3. Объекты инфраструктуры, обоснование выбора дорожного графа и матрица расстояний OD", level=1, page_break=True, tracked=tracked_headings)
    add_h(doc, "3.1. Верификация 46 объектов инфраструктуры и отбор 44 допустимых ОИ", level=2)
    add_p(doc, "Из федерального перечня 378 объектов в слой infrastructure_active (stage1_routing.gpkg) сведены 46 актуальных ОИ (остальные 332 перенесены в infrastructure_excluded). Из отчётов 2025 г. подтянута фактическая приёмка fact_2025_t по 10 ключевым полигонам.")
    add_p(doc, "По итогам спутниковой проверки (28.11.2026) и скрипта 15_finalize_facilities_and_flows.py: (1) «Перегрузка с. Верхняя Тойма» (1-0073-29) смещена на 21,3 км к с. Верхняя Тойма (62.264089, 45.052967), при этом МПС п. Зеленник (1-0074-29) подтверждена; (2) Полигон ТБО Североонежск (2-0028-29) исключён как выведенный в 2022 г.; (3) Полигон ТБО Савинский (2-0026-29) переведён в restricted_suspended (эксплуатация не подтверждена). Итого к маршрутизации допущены 44 ОИ: 20 полигонов захоронения, 20 МПС, 3 обработки, 1 утилизация.")

    add_h(doc, "3.2. Детальное сравнение дорожных графов (road_vse_IAS vs Геопортал vs OSM)", level=2)
    add_p(doc, "В папке проекта «Дорожная сеть» представлены «Общий граф/road_vse_IAS.shp» и «Граф дорог c Геопортала/lines_Граф дорог.shp» (с сопутствующими points_Граф дорог.shp). Ниже приведено количественное сопоставление обоих графов и сравнение с моделью OSM (таблицы 3.1–3.2).")

    add_table(
        doc,
        ["Критерий оценки", "Общий граф (road_vse_IAS.shp)", "Граф Геопортала (lines_Граф дорог.shp)", "OpenStreetMap (OSM, оценка)"],
        [
            ["Число линейных объектов", "17 813 (без noding)", "155 153 (после noding — 156 829 рёбер)", "Зависит от фильтра highway=*"],
            ["Длина сети (WGS 84)", "66 445,1 км", "75 329,9 км (+8 885 км к ИАС)", "Включает лесные просеки и тропы"],
            ["Топологическая связность", "БРАК: 14 117 компонент; макс. компонента 29 узлов", "СВЯЗНЫЙ: главная comp 0 = 120 429 узлов (92,1 %)", "Требует трудоёмкого noding и чистки"],
            ["Скорости и покрытия", "length=0, kph=0, level=None во всех строках", "vid_pokr (8 классов) и speed_f на 99,97 % рёбер", "В сельском севере АО заполнено фрагментарно"],
            ["Уличная сеть городов", "Практически отсутствует", "20 054 ребра (2 750,6 км) дорог по НП", "Избыточная дворово-тротуарная сеть"],
            ["Привязка 9 995 МНО", "Мед. 372,5 м; >500 м у 4 289 МНО (42,9 %)", "Мед. 7,8 м; ≤100 м у 9 767 (97,7 %); >500 м — 8", "Риск посадки на пешеходные проходы"],
            ["Вердикт для Этапа 1", "ОТКЛОНЁН (непригоден)", "ПРИНЯТ как эталонная основа НИР", "Только точечная дошивка на 2 узлах (Этап 2)"],
        ],
        col_widths=[3.4, 4.3, 4.6, 4.2],
        font_pt=9.0,
        caption="Таблица 3.1 — Количественное сравнение вариантов дорожного графа для Архангельской области",
    )

    add_table(
        doc,
        ["Класс покрытия (vid_pokr)", "Сегментов (исх.)", "Длина (WGS 84), км", "Доля, %", "Флаг is_unpaved / учёт в НИР"],
        [
            ["Труднопроезжие участки грунтовых дорог", "78 484", "46 850,9", "62,2 %", "1 (контроль распутицы и грунт. плеча)"],
            ["Улучшенные грунтовые дороги", "18 299", "13 910,5", "18,5 %", "1 (межпоселковые грунтовки)"],
            ["Грунтовые просёлочные дороги", "25 112", "7 878,0", "10,5 %", "1 (сельские просёлки)"],
            ["Шоссе (вкл. «шоссешоссе»)", "4 107", "3 505,2", "4,7 %", "0 (опорный магистральный каркас)"],
            ["Дороги по населённым пунктам", "20 054", "2 750,6", "3,6 %", "0 (уличная сеть 100 % городов и центров)"],
            ["Полевые и лесные дороги, тропинки", "9 097", "646,7", "0,9 %", "1 (дворовые/деревенские подъезды, сохранены)"],
            ["Итого исходный граф (после noding)", "155 153 (156 829)", "75 541,9 (75 329,9)", "100,0 %", "Расщепление 1 817 пересечений в скрипте 16"],
        ],
        right_align_cols={1, 2, 3},
        col_widths=[4.8, 2.4, 2.6, 1.8, 4.9],
        font_pt=9.0,
        caption="Таблица 3.2 — Распределение дорожной сети Геопортала по типам покрытия и скоростям",
    )
    add_p(doc, "Отказ от замены графа на OSM обусловлен достаточной точностью моделирования для регионального плеча (17,3–20,2 км): погрешность посадки на улицу Геопортала (медиана 7,8 м) относительно внутридворовых проездов OSM (10–30 м) составляет <0,15–0,20 % от т·км — на два порядка ниже неопределённости заполнения контейнеров. При этом сохранение класса «полевые и лесные дороги» в скрипте 16_prepare_road_graph.py обеспечило подъезды к 97,7 % площадок в радиусе 100 м без ложных обрывов.")

    add_h(doc, "3.3. Построение матрицы расстояний OD и контроль связности", level=2)
    add_p(doc, "В скрипте 17_snap_and_od_matrix.py выполнена двухпроходная привязка с защитой от малых тупиковых компонент (<50 узлов) и векторный расчёт кратчайших путей Дейкстры (scipy.sparse.csgraph.dijkstra) по всем 44 активным ОИ и 9 995 МНО. Получена 372 441 достижимая пара с сохранением dist_net_km, dist_straight_km, detour_ratio, travel_time_min и unpaved_km. Достижимость хотя бы одного активного ОИ равна 99,49 % массы (9 854 МНО), полигонов захоронения — 99,28 % (9 800 МНО, 310 705 т). Медиана detour_ratio до ближайшего полигона равна 1,413 (P95 = 2,840). Изолированы 141 МНО (1 594,3 т = 0,51 %), для которых дорожный пробег не импутируется (таблица 3.3).")

    add_table(
        doc,
        ["Муниципальное образование", "Населённый пункт / группа", "МНО", "Масса, т", "Физическая причина изоляции в графе"],
        [
            ["Онежский МО", "Малошуйка, Куша, Золотуха, Унежма, Нименьга и др.", "83", "1 102,8", "Левый берег р. Онеги / отсутствие моста"],
            ["Приморский МО", "пос. Соловецкий (фрагмент comp 7)", "23", "192,2", "Островная территория, разрыв 200 м от МСК"],
            ["ГО «Мирный» (ЗАТО)", "Мирный (ведомственные контуры)", "7", "185,3", "Обособленные закрытые проезды внутри ЗАТО"],
            ["МО «Северодвинск»", "пос. Белое Озеро (comp 6)", "11", "31,7", "Обособленная лесная/пристанционная дорога"],
            ["Прочие 4 МО", "Малые лесные хутора за разрывами >300 м", "17", "82,3", "Отдельные удалённые подъезды"],
            ["Итого изолированных МНО без ОИ", "Учтены отдельно в балансе", "141", "1 594,3", "0,51 % массы слоя; пробег равен NULL"],
        ],
        right_align_cols={2, 3},
        col_widths=[3.6, 4.6, 1.3, 1.8, 5.2],
        font_pt=8.5,
        caption="Таблица 3.3 — Изолированные от дорожной связи МНО в графе Геопортала (сценарий S0)",
    )

    # =========================================================================
    # ГЛАВА 4. МАТЕМАТИЧЕСКАЯ МОДЕЛЬ, 2x2, LP S5_opt, МОНТЕ-КАРЛО И КАРТЫ
    # =========================================================================
    add_h(doc, "4. Сценарное моделирование, факторный план 2×2, LP-оптимум, Монте-Карло и карты Э1-К01–К05", level=1, page_break=True, tracked=tracked_headings)
    add_h(doc, "4.1. Математическая постановка и многокритериальная оценка сценариев (S0–S5)", level=2)
    add_h(doc, "4.1.1. Формальная математическая постановка задачи маршрутизации (S0–S5)", level=3)
    add_p(doc, "Пусть задано множество контейнерных потоковых записей I (|I| = 13 010), разделённых по видам отходов s ∈ S = {СТКО, РТКО, КГО}, и множество уникальных точек МНО M (|M| = 9 995), привязанных к множеству допустимых объектов инфраструктуры J = J_d ∪ J_t ∪ J_p ∪ J_r (|J| = 44, где J_d — 20 полигонов захоронения, J_t — 20 МПС, J_p — 3 объекта обработки, J_r — 1 объект утилизации). Через G = (V, E) обозначен топологический граф дорог с весами длин d(e) по эллипсоиду WGS 84 и временем хода τ(e) = 60 · d(e)/v(e).")
    add_p(doc, "Для каждой строки i ∈ I годовая модельная масса в варианте расчёта v ∈ {base, cal, cap, model} определяется по формуле (1), а суммарная транспортная работа в сценарии Sc — по целевому функционалу (2):")
    eq1 = (
        _mssub(_mr("m"), _mr("i"), _mdelim(_mr("v")))
        + _mr(" = ")
        + _msub(_mr("Cap", plain=True), _mr("i"))
        + _mr(" · ")
        + _msub(_mr("F"), _mr("i"))
        + _mr(" · ")
        + _msub(_mr("ρ"), _mr("s"))
        + _mr(" · ")
        + _msub(_mr("K"), _mr("зап", plain=True))
        + _mr(" · ")
        + _msub(_mr("k"), _mr("МО", plain=True))
        + _mdelim(_mr("v"))
        + _mr(",")
    )
    eq2 = (
        _msup(_mr("W"), _mdelim(_mr("Sc", plain=True)))
        + _mr(" = ")
        + _mnary(
            "∑",
            _mr("i ∈ ") + _msub(_mr("I"), _mr("route", plain=True)),
            "",
            _mssub(_mr("m"), _mr("i"), _mdelim(_mr("v")))
            + _mr(" · ")
            + _mdelim(
                _msub(_mr("d"), _mr("1")) + _mdelim(_mr("i, ") + _msub(_mr("j"), _mr("1")) + _mdelim(_mr("i")))
                + _mr(" + ")
                + _msub(_mr("d"), _mr("2")) + _mdelim(_msub(_mr("j"), _mr("1")) + _mdelim(_mr("i")) + _mr(", ") + _msub(_mr("j"), _mr("2")) + _mdelim(_mr("i")))
            ),
        )
        + _mr(",")
    )
    add_omml_formula(doc, eq1, "1")
    add_omml_formula(doc, eq2, "2")
    add_p(doc, "где d_2(j_1, j_2) = 0 при прямом вывозе (j_1 ∈ J_d). В сценариях с ограничениями мощности (S2, S1_cap, S5_opt, S5_opt_2leg_free, S5_opt_2leg_sort) для каждого объекта j ∈ J задаётся жёсткий годовой предел приёмки C_j (3), в двухплечевой схеме S1 действует условие пространственной рациональности МПС (4), а в эталонных постановках линейного программирования (LP) решаются задачи минимизации работы для 1-плечевой сети S5_opt (5)–(6) и 2-плечевой сети (7)–(9). В 2-плечевой задаче для каждого материкового МНО i ∈ M_d вводятся непрерывные потоковые переменные прямого вывоза x_{i,d} ≥ 0 (на полигоны d ∈ J_d) и двухплечевого вывоза y_{i,m,d} ≥ 0 (через промежуточный ОИ m ∈ J_t ∪ J_p на полигон d ∈ J_d):")
    eq3 = (
        _mnary("∑", _mr("i: j₁(i)=j ∨ j₂(i)=j"), "", _msub(_mr("m"), _mr("i")))
        + _mr(" ≤ ")
        + _msub(_mr("C"), _mr("j"))
        + _mr(" = min{ ")
        + _msub(_mr("P"), _mr("год,j", plain=True))
        + _mr(", ")
        + _msub(_mr("R"), _mr("ост,j", plain=True))
        + _mr(" },")
    )
    eq4 = (
        _mr("d") + _mdelim(_mr("i, ") + _msub(_mr("j"), _mr("t")))
        + _mr(" ≤ 25 км   ∧   d") + _mdelim(_mr("i, ") + _msub(_mr("j"), _mr("t")))
        + _mr(" ≤ 0,45 · ")
        + _msub(_mr("min", plain=True), _mr("d ∈ ") + _msub(_mr("J"), _mr("d")))
        + _mr(" d") + _mdelim(_mr("i, d"))
        + _mr(",")
    )
    eq5 = (
        _msub(_mr("min", plain=True), _mr("x ≥ 0"))
        + _mr(" ")
        + _mnary(
            "∑",
            _mr("i ∈ ") + _msub(_mr("M"), _mr("d")),
            "",
            _mnary("∑", _mr("j ∈ ") + _msub(_mr("J"), _mr("d")), "", _mr("d(i, j) · ") + _msub(_mr("x"), _mr("i,j"))),
        )
        + _mr("   (S5_opt),", plain=True)
    )
    eq6 = (
        _mnary("∑", _mr("j ∈ ") + _msub(_mr("J"), _mr("d")), "", _msub(_mr("x"), _mr("i,j")))
        + _mr(" = ") + _msub(_mr("M"), _mr("i")) + _mr(" ∀i ∈ ") + _msub(_mr("M"), _mr("d"))
        + _mr(";     ")
        + _mnary("∑", _mr("i ∈ ") + _msub(_mr("M"), _mr("d")), "", _msub(_mr("x"), _mr("i,j")))
        + _mr(" ≤ ") + _msub(_mr("C"), _mr("j")) + _mr(" ∀j ∈ ") + _msub(_mr("J"), _mr("d"))
        + _mr(",")
    )
    eq7 = (
        _msub(_mr("min", plain=True), _mr("x, y ≥ 0"))
        + _mr(" ")
        + _mdelim(
            _mnary("∑", _mr("i, d"), "", _mr("d(i, d)·") + _msub(_mr("x"), _mr("i,d")))
            + _mr(" + ")
            + _mnary("∑", _mr("i, m, d"), "", _mdelim(_mr("d(i, m)+d(m, d)")) + _mr("·") + _msub(_mr("y"), _mr("i,m,d"))),
            beg="[", end="]",
        )
        + _mr("   (S5_opt_2leg),", plain=True)
    )
    eq8 = (
        _mnary("∑", _mr("m, d"), "", _msub(_mr("y"), _mr("i,m,d")))
        + _mr(" + ")
        + _mnary("∑", _mr("d"), "", _msub(_mr("x"), _mr("i,d")))
        + _mr(" = ") + _msub(_mr("M"), _mr("i")) + _mr(" ∀i;   ")
        + _mnary("∑", _mr("i, m"), "", _msub(_mr("y"), _mr("i,m,d")))
        + _mr(" + ")
        + _mnary("∑", _mr("i"), "", _msub(_mr("x"), _mr("i,d")))
        + _mr(" ≤ ") + _msub(_mr("C"), _mr("d")) + _mr(" ∀d;   ")
        + _mnary("∑", _mr("i, d"), "", _msub(_mr("y"), _mr("i,m,d")))
        + _mr(" ≤ ") + _msub(_mr("C"), _mr("m")) + _mr(" ∀m ∈ ") + _msub(_mr("J"), _mr("t")) + _mr("∪") + _msub(_mr("J"), _mr("p"))
        + _mr(",")
    )
    eq9 = (
        _mnary("∑", _mr("i, m ∈ J_p^Арх, d"), "", _msub(_mr("y"), _mr("i,m,d")))
        + _mr(" ≥ 79 200 т   (только для S5_opt_2leg_sort).")
    )
    add_omml_formula(doc, eq3, "3")
    add_omml_formula(doc, eq4, "4")
    add_omml_formula(doc, eq5, "5")
    add_omml_formula(doc, eq6, "6")
    add_omml_formula(doc, eq7, "7")
    add_omml_formula(doc, eq8, "8")
    add_omml_formula(doc, eq9, "9")
    add_p(doc, "Ограничения (8) полностью соответствуют матрицам A_eq2 и A_ub2_free программного кода (баланс вывоза каждого МНО i и лимиты приёмки всех полигонов d и промежуточных объектов m); дополнительное условие (9) активируется только в постановке S5_opt_2leg_sort, тогда как в свободном 2-плечевом оптимуме S5_opt_2leg_free оно снято. Отметим методологическое ограничение релаксации LP: непрерывные переменные x_{i,j}, x_{i,d}, y_{i,m,d} ≥ 0 допускают расщепление потока пограничного МНО между двумя объектами, поэтому решения (5)–(9) задают строгую нижнюю границу для любой целочисленной (MILP) схемы. В жадном алгоритме S2 записи I упорядочиваются по убыванию Δd_i = d_{i,(2)} − d_{i,(1)}, после чего последовательно назначаются на ближайший полигон со свободным остатком C_j − U_j ≥ m_i (таблица 4.1).")

    add_table(
        doc,
        ["Обозначение", "Смысл параметра / переменной", "Принятое значение в расчёте", "Источник"],
        [
            ["Cap_i", "Суммарная ёмкость контейнеров потока на МНО, м³", "0,04…32,0 м³ (Σ = 26 481,7 м³)", "ФГИС УТКО (Слияние_all)"],
            ["F_i", "Восстановленная годовая частота вывоза на 2026 г.", "0…365 (для «По заявкам» F_req = 12 усл.)", "Скрипты 06–09, 11"],
            ["ρ_s, K_зап", "Плотность (ТКО/КГО) и коэффициент заполнения", "0,14 / 0,15 т/м³; K_зап = 0,60", "ПП АО № 5п, скрипт A2"],
            ["k_МО(v)", "Калибровочный множитель МО (mass_scale_mo)", "1,0 (cal) / [0,22…18,15] (model)", "Выгрузка реестра МО.xlsx"],
            ["C_j", "Допустимая годовая приёмка ОИ, т/год", "min(power_year_t, rest_cap_t)", "infrastructure_active"],
            ["L_МПС, α_МПС", "Пороги захвата МПС в двухплечевой схеме S1", "≤ 25 км; ≤ 0,45 · d_disposal (обработка ≤ 30 км)", "Скрипт 18_calc_scenarios"],
            ["x_{i,j}, x_{i,d}, y_{i,m,d}", "Непрерывные потоки 1-пл. и 2-пл. в LP-задачах", "Решается HiGHS (scipy.optimize.linprog)", "Скрипт A5_scientific"],
        ],
        col_widths=[2.8, 5.2, 4.9, 3.6],
        font_pt=9.0,
        caption="Таблица 4.1 — Сводная спецификация параметров математической модели (S0–S5)",
    )

    add_h(doc, "4.1.2. Факторный план 2×2 (главные эффекты и взаимодействие) и LP-оптимумы S5_opt", level=2)
    add_p(doc, "В исходной постановке сопоставлялись двухплечевой сценарий S1 без лимитов и одноплечевой сценарий S2 с лимитами, что смешивало эффект сортировки/МПС и эффект ограничений мощности. Для строгого ортогонального разделения факторов в скрипте A5 рассчитана недостающая ячейка факторной матрицы S1_cap (два плеча при одновременных жёстких лимитах на МПС, сортировку АМПК+АМСК 79,2 тыс. т и полигоны), вычислены главные эффекты и взаимодействие 2×2 (таблицы 4.2 и 4.3), а также решены три LP-задачи: S5_opt (1 плечо), свободный 2-плечевой оптимум S5_opt_2leg_free (без (9)) и 2-плечевой оптимум с обязательной сортировкой S5_opt_2leg_sort (с (9)).")

    f_rows = [
        [r["Код"], r["Плечи"], r["Лимиты ОИ"], r["Алгоритм"], fmt_int(r["Работа_ткм"]), fmt_dec(r["Плечо_км"], 2), f"{int(r['Перегрузов_полиг'])} / {int(r['Перегрузов_всего_ОИ'])}", fmt_dec(r["Обработка_т"], 1)]
        for _, r in df_fact.iterrows()
    ]
    add_table(
        doc,
        ["Код", "Плечи сети", "Лимиты ОИ", "Алгоритм", "Работа, т·км", "Плечо, км", "Полиг./все", "Обработка, т"],
        f_rows,
        right_align_cols={4, 5, 6, 7},
        col_widths=[2.1, 2.9, 2.4, 2.2, 1.9, 1.3, 1.7, 2.0],
        font_pt=8.0,
        caption="Таблица 4.2 — Факторный эксперимент 2×2 (S0, S1, S2, S1_cap) и LP-эталоны S5_opt / S5_opt_2leg",
    )

    add_p(doc, "Примечание к таблице 4.2: в столбце «Полиг./все» показаны раздельно превышения годового лимита C_j среди 20 полигонов захоронения и среди всех 44 ОИ. В S0 перегружены 4 полигона + 1 островная МПС Кегостров (итого 5); в S1 без лимитов — 4 полигона + 1 узел обработки (АМСК 1-0039-29: 82 747,8 > 39 900 т; совместно АМПК+АМСК 113 466,8 > 79 200 т; с Соловками 113 586,8 т) + 9 МПС (итого 14 ОИ). В сценариях с ограничениями (S2, S1_cap, S5_opt, S5_opt_2leg_free, S5_opt_2leg_sort) перегрузы всех 4 полигонов, сортировки и материковых МПС сведены к 0; единственное оставшееся превышение («1») — изолированная островная МПС Кегостров (1-0079-29: 514,8 т при заниженном паспорте 200,0 т; табл. Б.1–Б.2), где переброска на материк без моста невозможна (Рекомендация 6). Объём 109,5 т (24 строки СТКО) в столбце «Обработка» отражает прямую островную доставку МНО п. Соловецкий на объект 2-0034-29 (в реестре отнесённый к processing), а не многоплечевую городскую сортировку; в сценариях S1, S1_cap и S5_opt_2leg_sort к нему добавляется второй островной поток Соловков — КГО (2 строки, +10,59 т → итого 120,0 т на 2-0034-29). В свободном оптимуме S5_opt_2leg_free (128,2 т) из этих 128,2 т ровно 109,5 т составляет островная доставка, а +18,7 т — вырожденная по стоимости (d(i,m)+d(m,d) = d(i,d)) альтернатива прохождения материкового потока через узел processing при нулевом штрафе расстояния (<0,001 тыс. рейсов → 0,0 тыс. в табл. 4.8).")

    eff_rows = [
        [r["Эффект"], r["Тип"], ("+" if r["Эффект_ткм"] > 0 else "") + fmt_int(r["Эффект_ткм"]), ("+" if r["Проц_к_S0"] > 0 else "") + fmt_dec(r["Проц_к_S0"], 2) + "%"]
        for _, r in df_eff.iterrows()
    ]
    add_table(
        doc,
        ["Фактор / контраст 2×2", "Статистический смысл", "Эффект, т·км", "% к S0"],
        eff_rows,
        right_align_cols={2, 3},
        col_widths=[5.3, 5.9, 3.0, 2.3],
        font_pt=8.5,
        caption="Таблица 4.3 — Ортогональные главные эффекты, взаимодействие и простые эффекты плана 2×2",
    )

    add_p(doc, "Анализ факторной матрицы 2×2 (таблица 4.3) даёт три фундаментальных результата: (1) главный эффект перехода к 2 плечам составляет +451 084 т·км (+8,37 % к S0), главный эффект введения лимитов — +488 695 т·км (+9,07 % к S0), а взаимодействие факторов отрицательно: −102 487 т·км (−1,90 % на полуфактор в контрасте ±1, строка AB таблицы 4.3) или суммарная разность разностей DiD = S1_cap − S2 − S1 + S0 = −204 975 т·км (−3,80 % к S0, строка DiD таблицы 4.3). Отрицательное взаимодействие доказывает, что лимиты (S2) и 2-плечевая схема (S1) частично замещают друг друга (добавление плеч при наличии лимитов даёт +348 596 т·км = +6,47 % к S0 или +5,83 % к S2 вместо +10,27 % без лимитов); (2) свободный 2-плечевой оптимум S5_opt_2leg_free (5 980 500 т·км) в точности совпал с 1-плечевым LP-оптимумом S5_opt — в силу неравенства треугольника на дорожном графе d(i,d) ≤ d(i,m)+d(m,d) промежуточная перегрузка не может уменьшить чистые тонно-километры при тех же лимитах полигонов; (3) следовательно, перерасход +199 772 т·км (+3,34 %) в S5_opt_2leg_sort (6 180 272 т·км) является чистой логистической ценой принудительной сортировки ≥ 79 200 т в Архангельске (а жадный S1_cap имеет зазор +2,41 % к S5_opt_2leg_sort).")

    # Сводная таблица S0-S4 из scenario_register.csv
    reg_rows = [[r["scenario_id"], r["scenario_name"], fmt_dec(r["w_avg_km_model"], 2), fmt_dec(r["w_avg_unp_km_model"], 2), fmt_int(r["total_tkm_model"]), fmt_int(r["total_tkm_no_kor"]), fmt_int(r["total_tkm_cal"]), fmt_int(r["total_tkm_cap"])] for _, r in df_reg.iterrows()]
    add_table(doc, ["Код", "Сценарий маршрутизации", "Плечо, км", "Грунт, км", "Работа model, т·км", "Без Коряжмы, т·км", "Работа cal, т·км", "Работа cap, т·км"], reg_rows, right_align_cols={2, 3, 4, 5, 6, 7}, col_widths=[1.0, 5.1, 1.4, 1.4, 2.0, 2.0, 1.8, 1.8], font_pt=8.5, caption="Таблица 4.4 — Сводные логистические показатели базовых сценариев S0–S4 в трёх вариантах массы")

    add_h(doc, "4.1.3. Двухрежимная оценка неопределённости Монте-Карло (N = 1000) и парный тест ΔW", level=2)
    add_p(doc, "Входные параметры модели обладают априорной вариативностью: ρ_ТКО ∈ Triangular(0,119; 0,140; 0,161) т/м³, ρ_КГО ∈ Triangular(0,125; 0,150; 0,175) т/м³, K_зап ∈ Triangular(0,50; 0,60; 0,70), частота «По заявкам» F_req ∈ Uniform[6; 24] (18,3 % строк) и джиттер графа N(1; 0,015), усечённый в [0,95; 1,05] (±5 % макс.). В скрипте A5 выполнена симуляция Монте-Карло (N = 1 000 парных реализаций) в двух режимах: (а) нормированный ансамбль model (баланс каждого МО в каждом прогоне строго нормируется на эталон ФГИС УТКО — варьирует только внутрирайонная структура и граф), и (б) ненормированный физический ансамбль cal (табл. 4.5). Рассчитаны парная разность ΔW = W(S2) − W(S4) (табл. 4.6) и вероятности перегруза (табл. 4.7).")

    mc_rows = [
        [r["scenario_id"], fmt_int(r["mod_mean_tkm"]), f"[{fmt_int(r['mod_p2_5_tkm'])}; {fmt_int(r['mod_p97_5_tkm'])}]", "±" + fmt_dec(r["mod_ci_pct"], 2) + "%", fmt_int(r["cal_mean_tkm"]), f"[{fmt_int(r['cal_p2_5_tkm'])}; {fmt_int(r['cal_p97_5_tkm'])}]", "±" + fmt_dec(r["cal_ci_pct"], 1) + "%"]
        for _, r in df_mc.iterrows()
    ]
    add_table(
        doc,
        ["Сцен.", "Среднее model", "95 % ДИ (model), т·км", "±ДИ mod", "Среднее cal", "95 % ДИ (cal), т·км", "±ДИ cal"],
        mc_rows,
        right_align_cols={1, 2, 3, 4, 5, 6},
        col_widths=[1.1, 2.3, 3.8, 1.6, 2.2, 3.9, 1.6],
        font_pt=8.0,
        caption="Таблица 4.5 — Двухрежимные доверительные интервалы транспортной работы (Монте-Карло, N = 1 000)",
    )

    pair_rows = [
        [r["Ансамбль"], fmt_int(r["dW_mean_tkm"]), f"[{fmt_int(r['dW_p2_5'])}; {fmt_int(r['dW_p97_5'])}]", "+" + fmt_dec(r["rel_mean_pct"], 2) + "%", f"[{fmt_dec(r['rel_p2_5_pct'], 2)}; {fmt_dec(r['rel_p97_5_pct'], 2)}]%"]
        for _, r in df_pair.iterrows()
    ]
    add_table(
        doc,
        ["Ансамбль Монте-Карло", "Среднее ΔW, т·км", "95 % ДИ ΔW, т·км", "Отн. ΔW/S4", "95 % ДИ отн. ΔW"],
        pair_rows,
        right_align_cols={1, 2, 3, 4},
        col_widths=[4.2, 2.8, 4.1, 2.3, 3.1],
        font_pt=9.0,
        caption="Таблица 4.6 — Парное распределение разности ΔW = W(S2) − W(S4) на одних и тех же реализациях",
    )

    ov_sub = df_ov[(df_ov["P_overload_S0_model"] > 0) | (df_ov["P_overload_S0_cal"] > 0)].copy()
    ov_rows = [
        [r["reg_num"], str(r["name"])[:44], fmt_int(r["limit_t"]), fmt_dec(r["P_overload_S0_model"], 3), fmt_dec(r["P_overload_S0_cal"], 3), fmt_dec(r["P_overload_S4_model"], 3)]
        for _, r in ov_sub.iterrows()
    ]
    add_table(
        doc,
        ["Рег. №", "Полигон (объекты с P > 0)", "Лимит, т", "P(S0 model)", "P(S0 cal)", "P(S4 model)"],
        ov_rows,
        right_align_cols={2, 3, 4, 5},
        col_widths=[1.8, 7.2, 1.8, 1.9, 1.9, 1.9],
        font_pt=8.5,
        caption="Таблица 4.7 — Стохастическая оценка вероятности превышения годовой мощности/остатка",
    )
    add_p(doc, "Результаты двухрежимного Монте-Карло полностью устраняют кажущееся противоречие (примечание: среднее ансамбля model в таблице 4.5 на +0,04…+0,06 % выше детерминированной оценки в таблице 4.2 — S0: 5 391 680 против 5 389 694 т·км — за счёт математического ожидания F_req ~ U[6;24] = 15 против условной базы F=12 и нелинейности внутрирайонной перенормировки при смещении долей потоков). В нормированном ансамбле model интервалы S2 (5,97–6,00 млн) и S4 (5,71–5,74 млн) не пересекаются. В ненормированном ансамбле cal (ДИ ±17,5 %) при парном сравнении S2 гарантированно длиннее S4 в 100 % прогонов: ΔW = +260 435 [258 878; 261 933] т·км (+4,55 %) в model и +250 370 [209 881; 298 129] т·км (+3,75 %) в cal. Вероятность перегруза Шипицыно, Мартаково, Онеги и Яренска в model равна P = 1,000 (в cal Яренск P = 0,000 до масштабирования, а Лешуконское, Вельск и Березник достигают P_cal = 0,998–1,000 из-за «бумажных» графиков).")

    add_h(doc, "4.1.4. Расширенные операционные метрики для всех 9 сценариев и чувствительность ставок", level=2)
    add_p(doc, "Поскольку тонно-километры не отражают экономию 20-тонных автопоездов на втором плече и уязвимость к распутице, в таблице 4.8 сведены многокритериальные показатели по всем 9 сценариям (включая S1_cap, S5_opt, S5_opt_2leg_free и S5_opt_2leg_sort). Нормативная база ставок: предельный тариф РО на II полугодие 2026 г. равен 1 182,32 ₽/м³, что при единой расчётной плотности модели ρ = 0,140 т/м³ даёт 8 445 ₽/т; отсюда прямая магистральная транспортная составляющая принята равной ~28 ₽/(т·км) по асфальту и 42 ₽/(т·км) по грунту на 1-м плече (мусоровоз ~5,5 т) и 14 / 21 ₽/(т·км) на 2-м плече (автопоезд 20 т), без внутрипоселкового сбора и CapEx МПС. Выбросы CO₂ рассчитаны по норме 2,68 кг/л дизеля (0,095 кг/(т·км) асфальт, ×1,25 грунт, 0,055 на 2-м плече). В таблице 4.9 выполнен анализ чувствительности вывода к соотношению ставок 1-го и 2-го плеча.")
    ext_rows = [
        [r["scenario_id"], fmt_dec(r["t_one_med_min"], 1), fmt_dec(r["t_one_p95_min"], 1), fmt_dec(r["share_gt2h_pct"], 1) + "%", fmt_dec(r["trips_leg2_k"], 1), fmt_dec(r["unp_tkm_pct"], 1) + "%", fmt_dec(r["rasput_time_share_pct"], 1) + "%", fmt_dec(r["cost_haul_mln_rub"], 1), fmt_int(r["cost_haul_per_t_rub"]), fmt_dec(r["co2_tons"], 1)]
        for _, r in df_ext.iterrows()
    ]
    add_table(
        doc,
        ["Сценарий", "t мед.", "t P95", ">2ч", "Рейсы 2 пл.", "Грунт", "Время расп.", "Затр., млн ₽", "Уд. ₽/т", "CO₂, т"],
        ext_rows,
        right_align_cols={1, 2, 3, 4, 5, 6, 7, 8, 9},
        col_widths=[2.5, 1.2, 1.2, 1.3, 1.7, 1.4, 1.6, 1.9, 1.7, 2.0],
        font_pt=7.5,
        caption="Таблица 4.8 — Многокритериальная оценка всех 9 сценариев (магистральное время, рейсы 2-го плеча, затраты и CO₂)",
    )
    sens_rows = [
        [r["Режим ставок"], fmt_dec(r["S2_mln_rub"], 1), fmt_dec(r["S1_mln_rub"], 1), fmt_dec(r["S1_cap_mln_rub"], 1), fmt_dec(r["S5_2leg_free_mln"], 1), fmt_dec(r["S5_2leg_sort_mln"], 1), fmt_dec(r["S1_vs_S2_pct"], 1) + "%", fmt_dec(r["LP2sort_vs_S2_pct"], 1) + "%"]
        for _, r in df_sens.iterrows()
    ]
    add_table(
        doc,
        ["Режим тарификации (1 пл. / 2 пл.)", "S2", "S1", "S1_cap", "LP2_free", "LP2_sort", "S1 vs S2", "LP2_sort vs S2"],
        sens_rows,
        right_align_cols={1, 2, 3, 4, 5, 6, 7},
        col_widths=[4.9, 1.4, 1.4, 1.5, 1.7, 1.7, 1.8, 2.1],
        font_pt=7.5,
        caption="Таблица 4.9 — Чувствительность прямых магистральных затрат (млн ₽/год) к соотношению ставок 1-го и 2-го плеча",
    )
    add_p(doc, "Сквозная таблица 4.8 показывает: во всех 9 сценариях для >96 % массы время хода в один конец не превышает 2 часов (P95 = 85,8–95,8 мин), а корректный учёт грунта на обоих плечах даёт долю времени движения в распутицу от 36,6 % (S1_cap) до 39,5 % (S0); в S5_opt_2leg_free значение 0,0 тыс. рейсов 2-го плеча соответствует 18,7 т (<0,001 тыс. рейсов) на вырожденном участке без штрафа длины. При действующих ограничениях мощности осуществимый по материковым ОИ 2-плечевой оптимум S5_opt_2leg_sort (единственное исключение — изолированная островная МПС Кегостров, не имеющая сухопутного выхода; см. Рекомендацию 6) при базовом соотношении ставок 2:1 (14 против 28 ₽) даёт экономию прямых магистральных затрат всего −0,8 % к S2 (192,4 млн ₽ / 618 ₽/т против 193,9 млн ₽ / 623 ₽/т) и −0,7 т CO₂. Тест чувствительности (таблица 4.9) устанавливает действующую границу смены выводов: в осуществимом по материковым ОИ сценарии S5_opt_2leg_sort преимущество исчезает уже при ставке 2-го плеча ~17 ₽/(т·км) (соотношение 1,65:1; при 17,5 ₽ уже +0,2 %). Потенциал же экономии −10,6 % (173,3 млн ₽) и граница 1,05:1 по сценарию S1 получены без учёта лимитов (АМПК+АМСК перегружены 113,5 > 79,2 тыс. т) и представляют верхнюю оценку при снятии ограничений за счёт строительства новых МПС и КПО.")

    add_h(doc, "4.2. Подробное описание и анализ пяти картографических материалов (Э1-К01 — Э1-К05)", level=2)
    add_p(doc, "Скриптом 19_prepare_stage1_maps_layers.py в GeoPackage stage1_routing.gpkg сформированы слои потоков всех пяти сценариев (flow_lines_S0..S4, включая двухплечевой плановый слой ТСОО flow_lines_S3), загрузки ОИ и метрик МО, а также выпущены 5 карт (300 dpi) с унифицированным зарамочным оформлением (линейный масштаб 100 км, стрелка «С↑», система координат WGS 84 и указание источника). Каждая карта приведена ниже в строгом порядке: описание → изображение → подпись.")

    map_descriptions = [
        ("4.2.1. Карта Э1-К01 — Размещение МНО и модельная масса", "E1_K01_mno_mass.png",
         "Рисунок 4.1 (Э1-К01) — Размещение мест накопления отходов и модельная масса ТКО (2026 г.)",
         "На рисунке 4.1 показана пространственная концентрация спроса: 9 995 площадок МНО (точечный фон), 28 крупнейших городов и центров НП, масштабированных по массе mass_model_t (83,9 % всего объёма), и оранжевая диагональная штриховка отсутствующих в слое «Слияние_all» МО (Пинежский и Мезенский МО, плюс резерв Новой Земли — 6 465 т). Наглядно видна сверхконцентрация образования в Архангельской агломерации (184,4 тыс. т = 58,9 %) и Котласско-Коряжемском узле."),
        ("4.2.2. Карта Э1-К02 — Дорожный граф, ОИ и диагностика привязки", "E1_K02_graph_facilities_snapping.png",
         "Рисунок 4.2 (Э1-К02) — Дорожный граф Геопортала, объекты инфраструктуры и диагностика привязки",
         "На рисунке 4.2 зафиксирована топологическая сеть НИР: 156 829 сегментов графа (твёрдое покрытие — тёмно-серый, грунтовки — оранжевый), все 46 объектов инфраструктуры по ролям (вкл. сдвинутую Верхнюю Тойму, приостановленный Савинский и выведенный Североонежск) и фиолетовые маркеры 141 изолированного МНО (левобережье р. Онеги, Соловки, Мирный, Белое Озеро)."),
        ("4.2.3. Карта Э1-К03 — Базовый сценарий S0 и перегруженные полигоны", "E1_K03_scenario_S0_overloads.png",
         "Рисунок 4.3 (Э1-К03) — Базовый сценарий S0 и выявленные перегруженные полигоны",
         "На рисунке 4.3 представлены линии прямого тяготения МНО к ближайшим полигонам и 4 перегруженных объекта: критический 7,9-кратный перегруз п. Шипицыно (1-0046-29: 22 569 т ≈ 22,6 тыс. т при остатке 2,85 тыс. т), а также превышения годовых лимитов на полигонах Онеги (6,2 > 4,2 тыс. т), Мартаково Каргопольского округа (4,2 > 2,6 тыс. т) и Яренска (2,07 > 2,0 тыс. т)."),
        ("4.2.4. Карта Э1-К04 — Перенаправление перегрузов в сценарии S2", "E1_K04_scenario_S2_S4_redirects.png",
         "Рисунок 4.4 (Э1-К04) — Перенаправление перегрузов в сценарии S2 и сопоставление транспортной работы S0–S4",
         "На рисунке 4.4 красным выделены 653 перенаправленных потока (23 431 т = 7,5 % массы), снимающих все перегрузы S0: переключение г.о. Котласа с Шипицыно на Коряжму (+13,0 км — уже подтверждённое фактом S4), а также «выталкивание» избытков Онеги на Северодвинск/Мирный (+89…+138 км) и Каргополя на Няндому (+76,5 км), количественный разбор нерациональности которого дан в главе 5."),
        ("4.2.5. Карта Э1-К05 — Приоритеты проверки качества данных перед Этапом 2", "E1_K05_verification_priorities.png",
         "Рисунок 4.5 (Э1-К05) — Карта приоритетов полевой и реестровой проверки перед Этапом 2",
         "На рисунке 4.5 сведены зоны риска перед переходом ко Второму этапу: отсутствующие МО (6 465 т), Коряжма (недоохват контейнеров при scale = 18,15), условные «заявочные» площадки (6 104 т), 85 потенциальных геодублей ближе 15 м, закрытые/приостановленные полигоны и узлы перегруза."),
    ]
    for subh, fname, cap, desc in map_descriptions:
        add_h(doc, subh, level=3)
        add_p(doc, desc, space_after=4)
        fpath = os.path.join(MAPS, fname)
        if os.path.exists(fpath):
            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.first_line_indent = Cm(0)
            p_img.paragraph_format.space_before = Pt(4)
            p_img.paragraph_format.space_after = Pt(2)
            p_img.paragraph_format.keep_with_next = True
            p_img.add_run().add_picture(fpath, width=Cm(16.0))
            p_cap = add_p(doc, cap, space_after=10, indent=False, align=WD_ALIGN_PARAGRAPH.CENTER, size=12)
            p_cap.runs[0].italic = True

    # =========================================================================
    # ГЛАВА 5. СРАВНЕНИЕ С ТСОО, ОБСУЖДЕНИЕ И РЕКОМЕНДАЦИИ
    # =========================================================================
    add_h(doc, "5. Сравнение с Территориальной схемой (ТСОО), обсуждение и инженерные рекомендации", level=1, page_break=True, tracked=tracked_headings)
    add_h(doc, "5.1. Расхождение прогнозируемых объёмов образования ТКО на 2026 г.", level=2)
    add_p(doc, "Сопоставление плановой таблицы А.22 ТСОО на 2026 год (457 986,9 т на 1-м плече и 486 350 т на 2-м плече А.23; при этом в ранней электронной модели НИР 2018 г. образования оценивались в 492 532,8 т) с официальным балансом ФГИС УТКО (318 297,0 т по РО, 319 424,4 т по 26 МО) выявило системное завышение планов ТСОО на +138 562,5 т (+43,4 %). Наибольшее превышение зафиксировано в Северодвинске (+38,2 тыс. т), Архангельске (+19,6 тыс. т), Вельском (+10,9 тыс. т) и Плесецком (+6,6 тыс. т) округах (таблица 5.1).")

    tsoo_rows = []
    for _, r in df_tsoo.iterrows():
        tsoo_rows.append([
            r["mo_name"], fmt_int(r["official_t"]), fmt_int(r["tsoo_2026_t"]), fmt_dec(r["delta_tsoo_vs_ref_pct"], 1) + "%",
            fmt_int(r["mass_model_t"]) if pd.notna(r["mass_model_t"]) else "резерв",
            fmt_dec(r["km_S0"], 1), fmt_dec(r["km_S2"], 1), fmt_dec(r["km_S4"], 1),
        ])
    tsoo_rows.append(["Итого по 26 МО", fmt_int(df_tsoo["official_t"].sum()), fmt_int(df_tsoo["tsoo_2026_t"].sum()), "+43,4%", fmt_dec(df_tsoo["mass_model_t"].sum(), 1), "17,3", "19,2", "18,4"])
    add_table(doc, ["Муниципальное образование", "Реестр МО, т", "ТСОО А.22, т", "Превыш.", "Модель, т", "S0 км", "S2 км", "S4 км"], tsoo_rows, right_align_cols={1, 2, 3, 4, 5, 6, 7}, col_widths=[4.6, 2.0, 2.0, 1.6, 2.1, 1.4, 1.4, 1.4], font_pt=8.5, caption="Таблица 5.1 — Сравнение объёмов ТСОО (А.22 на 2026 г.), реестра МО и плеч S0/S2/S4 по 26 МО")

    add_h(doc, "5.2. Инженерные рекомендации по корректировке потоков и Территориальной схемы", level=2)
    add_b(doc, "Снизить расчётный баланс ТСОО с 458 до ~318–320 тыс. т/год, опираясь на откалиброванную базу 312,96 тыс. т + резерв 6,47 тыс. т.", bold_prefix="1. Пересмотр расчётного баланса ТСОО (−138,6 тыс. т). ")
    add_b(doc, "Прекратить направление городского потока г. Котласа (19 436,8 т в 397 строках городской черты; по всему г.о. с пригородными НП — 22 946,8 т) на полигон п. Шипицыно (1-0046-29, остаток 2 851 т; весь географический поток на него в S0 равен 22 569 т ≈ 22,6 тыс. т) и официально закрепить Котлас, Котласский и Вилегодский округа за полигоном г. Коряжмы (1-0040-29, остаток 1,48 млн т). По 397 перенаправленным городским записям удлинение пути составляет +13,0 км (19,6 → 32,6 км), а в среднем по всему г.о. Котлас (таблица 5.1, с учётом пригородных НП, уже тяготевших к Коряжме) — +11,0 км (19,3 → 30,3 км; в факте S4 — 30,6 км), при снижении грунтового пробега.", bold_prefix="2. Юго-восточный узел (Котлас — Шипицыно — Коряжма). ")
    add_b(doc, "Не перебрасывать Архангельск и Новодвинск (~126,4 тыс. т) на полигон Северодвинска (остаток 300,3 тыс. т < 1,7 лет при объединении) до запуска КПО; расширить сортировки Архангельска с 79,2 минимум до 120 тыс. т/год.", bold_prefix="3. Архангельская агломерация и Северодвинск. ")
    add_b(doc, "Закрепить Плесецкий МО (9,7–11,1 тыс. т) на полигоне п. Плесецк (1-0060-29) при исключении Североонежска и приостановке Савинского; считать Плесецкий узел приоритетом № 1 Этапа 2 из-за остатка 17 360 т (~1,6–1,8 года).", bold_prefix="4. Плесецкий узел (критический горизонт ≤ 2 лет). ")
    add_b(doc, "Для Онеги (6,2 > 4,2 тыс. т/год при остатке 192,6 тыс. т) и Яренска пересмотреть годовой лимит мощности вместо нерациональной переброски: по 1 908 т перенаправленного избытка Онеги пробег в S2 вырастает до 158,0–179,6 км (+88,8…+137,6 км), что поднимает среднее плечо всего Онежского МО (7 218 т, таблица 5.1) с 24,9 до 60,9 км (+36,0 км); аналогично для Каргопольского МО (4 114 т) по 1 211 т перенаправленного в Няндому избытка плечо растёт на +76,5 км (17,6 → 94,1 км), а по МО в целом — с 29,6 до 56,8 км (+27,2 км). Целесообразно сопоставить переаттестацию Мартаково (остаток 54,9 тыс. т) и строительство МПС.", bold_prefix="5. Учёт нерациональных удлинений в S2 (Онега — Каргополь — Няндома). ")
    add_b(doc, "Аудировать заниженные паспорта малых МПС (Ломоносово 30 т, Хабарка 100 т, Кегостров 200 т, Вознесенье 250 т, В. Тойма 420 т).", bold_prefix="6. Корректировка паспортов МПС и островных схем. ")
    add_b(doc, "На Этапе 2 привлечь неиспользованный реестр ИОО ФГИС УТКО (143 155 записей) для детализации Пинежского, Мезенского МО и контроля Коряжмы, а также использовать реестр тарифов 2026 г. и перечень 47 перспективных ОИВ в новых сценариях S5_economic и S6_prospective.", bold_prefix="7. Ликвидация реестровых пробелов перед Этапом 2. ")

    add_h(doc, "5.3. Обсуждение результатов, границы применимости и сопоставление с аналогами", level=2)
    add_p(doc, "В зарубежных и отечественных исследованиях (Tavares et al., 2009; Chalkias & Lasaridi, 2009; Beliën et al., 2014; Sulemana et al., 2018) оптимизация ГИС-маршрутов на городских сетях даёт снижение пробега и расхода топлива на 5–20 %. Для сверхпротяжённого северного субъекта с разреженной сетью наши расчёты показывают иной структурный эффект: жадный учёт ограничений мощности в 1-плечевой сети (S2) практически не уступает глобальной нижней границе LP S5_opt (gap ≤ +0,0063 %), а свободный 2-плечевой оптимум S5_opt_2leg_free совпадает с S5_opt в силу неравенства треугольника (5 980 500 т·км). Принудительное сохранение действующей сортировки Архангельска ≥ 79,2 тыс. т (осуществимый по материковым ОИ 2-плечевой оптимум S5_opt_2leg_sort = 6 180 272 т·км; единственное исключение — изолированная островная МПС Кегостров, не имеющая сухопутного выхода, см. Рекомендацию 6; зазор S1_cap = +2,41 %) добавляет +3,34 % тонно-километров и при действующих лимитах даёт лишь −0,8 % экономии прямых магистральных затрат к S2 при ставках 2:1 (192,4 против 193,9 млн ₽). При этом 2×2-анализ вскрыл отрицательное взаимодействие плеч и лимитов (−3,80 % в DiD), а экономия до −10,6 % к S2 (173,3 млн ₽ по нереализуемому сейчас профилю S1) является теоретическим резервом при снятии ограничений мощности — для её реализации необходимо строительство новых районных МПС и 3 опорных КПО к 2028–2029 гг. при сбалансированном объёме ~320 тыс. т/год.")

    # =========================================================================
    # ГЛАВА 6. ПАСПОРТ КАЧЕСТВА
    # =========================================================================
    add_h(doc, "6. Паспорт качества пространственных данных (ГОСТ Р 57773-2017) и ограничения", level=1, page_break=True, tracked=tracked_headings)
    add_p(doc, "Полный паспорт качества оформлен в файле 04_Паспорт_качества_данных_Этап_1.md; сводные метрики сведены в таблицу 6.1.")
    add_table(
        doc,
        ["Элемент качества (ГОСТ Р 57773-2017)", "Контрольное значение и метод проверки"],
        [
            ["Полнота (атрибутивная)", "100 % заполнение частоты (13 010 / 13 010); 6 104 т (2,0 %) условно «По заявкам»."],
            ["Полнота (территориальная)", "23 из 26 МО в геометрии; +6 465,2 т резерва по 3 МО; покрытие контейнеров 78,7 %."],
            ["Топологическая согласованность", "0 дублей ключа; 85 флагов <15 м; 1 817 перекрёстков расщеплены; |Δмассы| ≤ 0,02 т; gap LP1 ≤ 0,0063 %, LP2 = 2,41 %."],
            ["Пространственная точность", "WGS 84; медиана привязки МНО 7,8 м (97,7 % ≤100 м); 141 МНО изолировано (0,51 % массы)."],
            ["Статистическая устойчивость и валидация", "Hold-out CV 15/8: r = 0,964–0,986 (MAPE 43,5–49,8 %); МК-ДИ ±0,3 % (model) / ±17,5 % (cal); парный перевес S2>S4 +4,55 %; Коряжма −4,6 %."],
        ],
        col_widths=[5.2, 11.3],
        font_pt=10,
        caption="Таблица 6.1 — Сводные показатели качества пространственных данных Этапа 1",
    )

    # =========================================================================
    # ЗАКЛЮЧЕНИЕ И СПИСОК ИСТОЧНИКОВ
    # =========================================================================
    add_struct_heading(doc, "Заключение", tracked=tracked_headings)
    add_p(doc, "Этап 1 НИР выполнен в полном объёме. Переход на календарь 2026 г., калибровка массы до 312 959,2 т (с честной фиксацией ошибки вневыборочной CV 43,5–49,8 % и независимым подтверждением Коряжмы через население и норматив с погрешностью −4,6 %), построение OD-матрицы для 372 441 пары на очищенном графе Геопортала, факторный эксперимент 2×2 (главные эффекты +8,37 % и +9,07 %, отрицательное взаимодействие DiD −3,80 %), глобальные LP-оптимумы S5_opt (5 980 500 т·км), S5_opt_2leg_free (5 980 500 т·км) и осуществимый по материковым ОИ 2-плечевой оптимум S5_opt_2leg_sort (6 180 272 т·км; единственное исключение — изолированная островная МПС Кегостров, не имеющая сухопутного выхода, см. Рекомендацию 6), двухрежимный Монте-Карло (парное превосходство W(S2)−W(S4) = +4,55 % [4,52; 4,58] % при P_overload = 1,00 в model для Шипицыно, Мартаково, Онеги и Яренска) и сквозная оценка времени, затрат (в т. ч. −0,8 % при действующих лимитах и верхний потенциал −10,6 % при вводе новых МПС и КПО) и чувствительности ставок по всем 9 сценариям сформировали статистически защищённую научную основу для приёмки в QGIS и планирования Этапа 2.")

    add_struct_heading(doc, "Список использованных источников", tracked=tracked_headings)
    sources = [
        "1. Федеральный закон от 24.06.1998 № 89-ФЗ «Об отходах производства и потребления».",
        "2. Постановление Правительства РФ от 22.09.2018 № 1130 «О разработке, общественном обсуждении, утверждении, корректировке территориальных схем в области обращения с отходами производства и потребления...».",
        "3. ГОСТ 7.32-2017. Отчёт о научно-исследовательской работе. Структура и правила оформления.",
        "4. ГОСТ Р 57773-2017. Пространственные данные. Качество данных.",
        "5. ГОСТ Р 57668-2017. Пространственные данные. Метаданные. Часть 1. Основные положения.",
        "6. Постановление Правительства Архангельской области от 24.03.2022 № 5п (нормативы накопления ТКО).",
        "7. Постановление Правительства Архангельской области от 29.05.2018 № 250-пп и отчёт НИР ООО «Большая тройка» (2018): Территориальная схема обращения с отходами Архангельской области (архив ЭМ и таблицы А.18, А.20, А.22, А.23).",
        "8. Данные ФГИС УТКО по Архангельской области за 2023–2026 гг. (реестры МНО, графиков вывоза, ОИ, МО, тарифов, ОИВ, ИОО и балансовые показатели РО/субъекта).",
        "9. Пространственные наборы ГАУ и Геопортала Архангельской области (lines_Граф дорог.shp, границы МО_1/МО_2, naselennye_punkty_AO_11072026.geojson).",
        "10. Beliën J., De Boeck L., Van Ackere J. Municipal Solid Waste Collection and Management Problems: A Literature Review // Transportation Science. 2014. Vol. 48(1). P. 78–102.",
        "11. Sulemana A., Donkor E. A., Forkuo E. K., Oduro-Kwarteng S. Optimal Routing of Solid Waste Collection Trucks: A Review of Methods // Journal of Engineering. 2018. Vol. 2018. P. 1–12.",
        "12. Sulemana A. et al. Effect of optimal routing on travel distance, travel time and fuel consumption of waste collection trucks // Management of Environmental Quality. 2019.",
        "13. Chalkias C., Lasaridi K. A GIS based model for the optimisation of municipal solid waste collection: The case study of Nikea, Athens, Greece // Waste Management. 2009.",
        "14. Tavares G., Zsigraiova Z., Semiao V., Carvalho M. G. Optimisation of MSW collection routes for minimum fuel consumption using 3D GIS modelling // Waste Management. 2009. Vol. 29(3). P. 1176–1185.",
        "15. Ghiani G., Manni A., Manni E., Toraldo M. The impact of an efficient collection sites location on the zoning phase in municipal solid waste management // Waste Management. 2014. Vol. 34(11). P. 1949–1956.",
        "16. Das S., Bhattacharyya B. K. Optimization of Municipal Solid Waste Collection and Transportation Routes // Waste Management. 2015. Vol. 43. P. 9–18.",
        "17. Hannan M. A. et al. Capacitated vehicle-routing problem model for scheduled solid waste collection and route optimization using PSO algorithm // Waste Management. 2018.",
        "18. Sanjeevi V., Shahabudeen P. Optimal routing for efficient municipal solid waste transportation by using ArcGIS application in Chennai, India // Waste Management & Research. 2015.",
        "19. Karadimas N. V., Doukas N., Kolokathi M., Defteraiou G. Routing optimization heuristics algorithms for urban solid waste transportation management // WSEAS Transactions on Computers. 2008.",
        "20. Методические материалы ППК «РЭО» и научные исследования по моделированию электронных территориальных схем обращения с отходами в северных и арктических регионах РФ (КиберЛенинка / РИНЦ, 2019–2025).",
    ]
    for s in sources:
        add_p(doc, s, indent=False, space_after=3, size=11.5)

    # =========================================================================
    # ПРИЛОЖЕНИЯ А–Е
    # =========================================================================
    add_struct_heading(doc, "Приложение А. Сводные показатели по 26 муниципальным образованиям", tracked=tracked_headings)
    mo_m_map = df_mo.set_index("МО").to_dict("index")
    tsoo_map = df_tsoo.set_index("mo_name").to_dict("index")
    app_a_rows = []
    for _, rr in df_ref.sort_values("official_t", ascending=False).iterrows():
        mo_n = rr["МО"]
        m_info = mo_m_map.get(mo_n)
        t_info = tsoo_map.get(mo_n, {})
        if m_info:
            app_a_rows.append([
                mo_n, fmt_int(m_info["строк"]), fmt_int(m_info["mass_base_t"]), fmt_int(m_info["mass_cal_t"]),
                fmt_int(m_info["mass_cal_cap_t"]), fmt_int(rr["official_t"]), fmt_dec(m_info["коэф_до_эталона"], 2),
                fmt_int(t_info.get("tsoo_2026_t")), fmt_dec(t_info.get("km_S0"), 1), fmt_dec(t_info.get("km_S2"), 1), fmt_dec(t_info.get("km_S4"), 1),
            ])
        else:
            app_a_rows.append([mo_n + " (нет в слое)", "0", "0", "0", "0", fmt_int(rr["official_t"]), "—", fmt_int(t_info.get("tsoo_2026_t")), "—", "—", "—"])
    app_a_rows.append(["Итого (23 МО слоя / 26 МО реестра)", "13 010", fmt_int(df_mo["mass_base_t"].sum()), fmt_int(df_mo["mass_cal_t"].sum()), fmt_int(df_mo["mass_cal_cap_t"].sum()), fmt_int(df_ref["official_t"].sum()), "—", fmt_int(df_tsoo["tsoo_2026_t"].sum()), "17,3", "19,2", "18,4"])
    add_table(doc, ["Муниципальное образование", "Строк", "base, т", "cal, т", "cap, т", "Эталон МО", "scale", "ТСОО 2026", "S0 км", "S2 км", "S4 км"], app_a_rows, right_align_cols={1, 2, 3, 4, 5, 6, 7, 8, 9, 10}, col_widths=[4.0, 1.0, 1.3, 1.3, 1.3, 1.4, 1.0, 1.4, 1.2, 1.3, 1.3], font_pt=8.0, caption="Таблица А.1 — Сводные показатели расчёта массы и средневзвешенных плеч по 26 муниципальным образованиям")

    add_struct_heading(doc, "Приложение Б. Полный реестр 46 объектов инфраструктуры и загрузки по сценариям", tracked=tracked_headings)
    meta_f = df_fac_sc[["reg_num", "name", "routing_role", "power_year_t", "rest_cap_t", "fact_2025_t"]].drop_duplicates("reg_num")
    piv_f = df_fac_sc.pivot(index="reg_num", columns="scenario_id", values="load_effective_model_t").reset_index()
    f_all = meta_f.merge(piv_f, on="reg_num")
    app_b_rows = []
    for _, r in f_all.sort_values(["routing_role", "S0"], ascending=[True, False]).iterrows():
        app_b_rows.append([r["reg_num"], str(r["name"])[:48], r["routing_role"], fmt_int(r["power_year_t"]), fmt_int(r["rest_cap_t"]), fmt_int(r["fact_2025_t"]), fmt_int(r["S0"]), fmt_int(r["S1"]), fmt_int(r["S2"]), fmt_int(r["S3"]), fmt_int(r["S4"])])
    for _, ex in df_audit46[df_audit46["Реестровый номер"].isin(["2-0026-29", "2-0028-29"])].iterrows():
        rn = ex["Реестровый номер"]
        rl = "restricted_suspended" if rn == "2-0026-29" else "excluded_decomm"
        app_b_rows.append([rn, str(ex["Наименование объекта"])[:48], rl, "—", "—", "—", "0", "0", "0", "0", "0"])
    add_table(doc, ["Рег. №", "Наименование объекта", "Роль", "Мощн.", "Остаток", "Факт 25", "S0", "S1", "S2", "S3", "S4"], app_b_rows, right_align_cols={3, 4, 5, 6, 7, 8, 9, 10}, col_widths=[1.4, 4.3, 1.8, 1.2, 1.3, 1.2, 1.1, 1.1, 1.1, 1.0, 1.0], font_pt=7.5, caption="Таблица Б.1 — Полный реестр 46 объектов инфраструктуры и расчётные нагрузки по базовым сценариям S0–S4 (т/год)")
    b2_rows = [
        [r["reg_num"], str(r["name"])[:48], r["routing_role"], fmt_int(r["limit_t"]), fmt_int(r["load_S1_cap_t"]), fmt_int(r["load_S5_opt_1leg_t"]), fmt_int(r["load_S5_opt_2leg_free_t"]), fmt_int(r["load_S5_opt_2leg_sort_t"])]
        for _, r in df_fac_a5.sort_values(["routing_role", "load_S1_cap_t"], ascending=[True, False]).iterrows()
    ]
    add_table(doc, ["Рег. №", "Наименование допустимого ОИ (44 объекта)", "Роль", "Лимит C_j", "S1_cap", "S5_opt", "LP2_free", "LP2_sort"], b2_rows, right_align_cols={3, 4, 5, 6, 7}, col_widths=[1.4, 5.1, 2.0, 1.6, 1.6, 1.6, 1.6, 1.6], font_pt=7.5, caption="Таблица Б.2 — Нагрузки на 44 допустимых ОИ в оптимизационных сценариях S1_cap, S5_opt, S5_opt_2leg_free и S5_opt_2leg_sort (т/год)")

    add_struct_heading(doc, "Приложение В. Топ-320 населённых пунктов по модельной массе ТКО (2026 г.)", tracked=tracked_headings)
    top320 = df_np_all.sort_values("mass_model_t", ascending=False).head(320)
    app_v_rows = [[f"{r['НП']} ({r['тип_НП']})" if pd.notna(r["тип_НП"]) and str(r["тип_НП"]).strip() else r["НП"], r["МО"], fmt_int(r["уник_МНО"]), fmt_int(r["СТКО"]), fmt_int(r["РТКО"]), fmt_int(r["КГО"]), fmt_int(r["mass_cal_t"]), fmt_int(r["mass_model_t"])] for _, r in top320.iterrows()]
    add_table(doc, ["Населённый пункт", "Муниципальное образование", "МНО", "СТКО, т", "РТКО, т", "КГО, т", "cal, т", "model, т"], app_v_rows, right_align_cols={2, 3, 4, 5, 6, 7}, col_widths=[3.4, 4.3, 1.2, 1.5, 1.4, 1.4, 1.6, 1.7], font_pt=8.0, caption="Таблица В.1 — Топ-320 населённых пунктов Архангельской области по модельной массе ТКО")

    add_struct_heading(doc, "Приложение Г. Программный пайплайн воспроизведения результатов (скрипты 01–03, 05–20, А1–А5)", tracked=tracked_headings)
    pipe_rows = [
        ["config.py / config.example.yaml", "Централизованное задание путей репозитория и данных ФГИС", "Корень репозитория"],
        ["diagnostics/01–03, 05", "Аудит структуры, ключей, интервалов n/m и уникальных графиков", "QGIS Python Console (read-only)"],
        ["pipeline/06–09, 11", "Пятиэтапное восстановление _Итоговое количество вывозов (13 010) и freq_status", "QGIS Python Console"],
        ["pipeline/10_calc_mass_scenarios.py", "Расчёт 4 вариантов массы (base/cal/cap/model) и коэффициентов МО", "QGIS Python Console"],
        ["pipeline/12–13", "Привязка к полигонам 1 112 НП, 28 городов и точечные слои масс", "settlement_mass_points.gpkg"],
        ["pipeline/14–15", "Сборка stage1_routing.gpkg и фиксация статусов 46 ОИ (Тойма/Савинский/Североонежск)", "stage1_routing.gpkg"],
        ["pipeline/16–17", "Топологический noding (1 817 пересечений), WGS 84 длины, привязка и матрица OD", "stage1_road_graph.gpkg"],
        ["pipeline/18_calc_scenarios_S0_S4.py", "Расчёт S0–S4 по 3 массам и потокам + 6 проверок", "stage1_routing.gpkg + analysis/*.csv"],
        ["pipeline/19–20", "Слои flow_lines_S0..S4 (вкл. S3), 5 PNG-карт и загрузка в QGIS для приёмки", "maps/*.png + QGIS"],
        ["analysis/A1–A4, A5_scientific_validation_and_milp.py", "Hold-out CV 15/8, 2×2 ANOVA, LP S5_opt / LP2 free & sort (HiGHS), 2-реж. МК, CO₂", "scripts/analysis/A5_*.csv"],
        ["tests/test_totals.py", "Автопроверка контрольных сумм, LP-границ, парного ДИ, путей и SHA-256", "python -m unittest"],
        ["report/build_technical_report.py", "Двухпроходная сборка отчёта ГОСТ 7.32-2017 (OMML + PAGEREF + PDF из Word COM)", "Отчет_НИР_Этап_1_ГОСТ_7_32_2017.docx/.pdf"],
    ]
    add_table(doc, ["Скрипт / модуль", "Назначение и ключевой результат", "Среда и выход"], pipe_rows, col_widths=[5.0, 7.5, 4.0], font_pt=9.0, caption="Таблица Г.1 — Программные модули воспроизведения Этапа 1 НИР (скрипты 01–03, 05–20 и А1–А5)")

    add_struct_heading(doc, "Приложение Д. Протокол шести перекрёстных проверок сценариев S0–S4", tracked=tracked_headings)
    add_p(doc, "Результаты обязательных перекрёстных проверок сведены в стандартизированные таблицы Д.1 и Д.2 (исходный машиночитаемый лог хранится в scripts/analysis/scenarios_crosschecks.txt).", space_after=4)
    d1_rows = [
        [
            r["scenario_id"],
            fmt_dec(r["total_model_t"], 1),
            fmt_dec(r["isolated_model_t"], 1),
            fmt_dec(r["cond_freq_model_t"], 1),
            fmt_int(r["total_tkm_model"]),
            fmt_int(r["total_tkm_no_kor"]),
            fmt_int(r["total_tkm_cal"]),
            fmt_int(r["total_tkm_cap"]),
        ]
        for _, r in df_reg.iterrows()
    ]
    add_table(
        doc,
        ["Сцен.", "Масса model, т", "Изол., т", "Усл., т", "т·км (model)", "Без Коряжмы", "т·км (cal)", "т·км (cap)"],
        d1_rows,
        right_align_cols={1, 2, 3, 4, 5, 6, 7},
        col_widths=[1.1, 2.2, 1.5, 1.5, 2.6, 2.6, 2.5, 2.5],
        font_pt=8.5,
        caption="Таблица Д.1 — Проверка массового баланса, изолированных/условных потоков и чувствительности (Проверки 1, 3, 4, 5)",
    )
    add_table(
        doc,
        ["Проверка / МО", "Контролируемые объекты и резерв", "Показатель, т", "Вывод контроля (Проверки 2 и 6)"],
        [
            ["Перегруз полигонов (S0/S1/S3/S4)", "Шипицыно (22 569 > 2 851), Онега (6 190 > 4 206), Мартаково (4 249 > 2 595), Яренск (2 073 > 2 000)", "4 полигона", "В S2, S1_cap, S5_opt, LP2_free и LP2_sort перегрузы 0"],
            ["Островная МПС Кегостров (1-0079-29)", "Изолированный островной спрос (без сухопутного моста); Рекомендация 6", "514,8 > 200,0", "Сохраняется во всех сценариях (0 перегрузов материковых ОИ)"],
            ["Перегруз обработки в S1", "АМСК (1-0039-29: 82 747,8 > 39 900); АМПК+АМСК 113 466,8 (>79 200); с Соловками 113 586,8", "113 467 > 79 200", "В S1_cap и S5_opt_2leg_sort ограничено ровно 79 200 т"],
            ["Пинежский МО (резерв)", "1-0059-29 Карпогоры (факт 2 400,7) + 1-0058-29 Воепала (761,7)", "4 455,9", "Учтён отдельным резервом (отсутствует в Слияние_all)"],
            ["Мезенский МО (резерв)", "1-0143-29 МПС Каменка → 1-0052-29", "1 604,3", "Учтён отдельным резервом"],
            ["г.о. «Новая Земля» (резерв)", "Локальная островная система вне графа", "405,1", "Учтён отдельным резервом; сумма резерва = 6 465,2 т"],
        ],
        right_align_cols={2},
        col_widths=[3.4, 5.8, 2.3, 5.0],
        font_pt=8.5,
        caption="Таблица Д.2 — Контроль перегруженных объектов (Проверка 2) и резерва отсутствующих МО (Проверка 6)",
    )

    add_struct_heading(doc, "Приложение Е. Сводная матрица «МО × сценарий» и плановые потоки ТСОО (2026 г.)", tracked=tracked_headings)
    app_e1_rows = [[r["scenario_id"], r["mo_name"], fmt_int(r["mass_model_t"]), fmt_int(r["tkm_model"]), fmt_int(r["tkm_cal"]), fmt_int(r["tkm_cap"]), fmt_dec(r["w_avg_km_model"], 2), fmt_int(r["cond_freq_t"]), fmt_int(r["isolated_t"])] for _, r in df_mo_sc.sort_values(["scenario_id", "mass_model_t"], ascending=[True, False]).iterrows()]
    add_table(doc, ["Сцен.", "Муниципальное образование", "model, т", "т·км (mod)", "т·км (cal)", "т·км (cap)", "Плечо, км", "Усл., т", "Изол., т"], app_e1_rows, right_align_cols={2, 3, 4, 5, 6, 7, 8}, col_widths=[1.1, 4.4, 1.5, 1.9, 1.9, 1.9, 1.3, 1.3, 1.2], font_pt=7.5, caption="Таблица Е.1 — Матрица показателей по 23 МО и базовым сценариям S0–S4 (115 записей)")

    app_e2_rows = [[r["mo_name"], fmt_int(r["mass_model_t"]), fmt_int(r["S1_cap_tkm"]), fmt_int(r["S5_opt_tkm"]), fmt_int(r["S5_opt_2leg_free_tkm"]), fmt_int(r["S5_opt_2leg_sort_tkm"])] for _, r in df_mo_a5.sort_values("mass_model_t", ascending=False).iterrows()]
    add_table(doc, ["Муниципальное образование (23 МО)", "Масса, т", "S1_cap, т·км", "S5_opt, т·км", "LP2_free, т·км", "LP2_sort, т·км"], app_e2_rows, right_align_cols={1, 2, 3, 4, 5}, col_widths=[5.9, 2.0, 2.1, 2.1, 2.2, 2.2], font_pt=8.0, caption="Таблица Е.2 — Матрица транспортной работы по 23 МО для оптимизационных сценариев S1_cap, S5_opt, S5_opt_2leg_free и S5_opt_2leg_sort")
    add_p(doc, "Примечание к таблице Е.2: для воспроизведения полных итогов LP-задач (5 980 500 и 6 180 272 т·км) к сумме по 11 609 материковым дугам файла A5_S5opt_2leg_arcs.csv (5 979 180,4 и 6 178 951,6 т·км, 310 705,5 т) добавляется фиксированная островная доставка routed_island_local_only (+1 320,1 т·км: Кегостров 1-0079-29 — 1 007,7 т·км, Соловки 2-0034-29 — 236,5 т·км, Пустошь 1-0110-29 — 75,9 т·км).", space_after=4, size=11.0)

    df_a22 = pd.read_csv(os.path.join(AN, "tsoo_planned_leg1_A22.csv"))
    df_a23 = pd.read_csv(os.path.join(AN, "tsoo_planned_leg2_A23.csv"))
    a22_26 = df_a22[df_a22["год"] == 2026]
    a23_26 = df_a23[df_a23["год"] == 2026]
    add_table(doc, ["Зона / МО (ТСОО А.22, 2026 г.)", "Плановый объект назначения", "Плановый объём, т"], [[r["зона"], r["объект"], fmt_int(r["тыс_т"] * 1000.0)] for _, r in a22_26.iterrows()], right_align_cols={2}, col_widths=[5.2, 8.3, 3.0], font_pt=8.0, caption="Таблица Е.3 — Плановые потоки первого плеча по таблице А.22 ТСОО на 2026 г. (101 связь)")
    add_table(doc, ["Откуда (А.23, 2026 г.)", "Куда", "Объём, т", "Расстояние, км"], [[r["откуда"], r["куда"], fmt_int(r["тыс_т"] * 1000.0), fmt_dec(r["расстояние_км"], 1)] for _, r in a23_26.iterrows()], right_align_cols={2, 3}, col_widths=[5.8, 5.9, 2.4, 2.4], font_pt=8.0, caption="Таблица Е.4 — Плановые потоки второго плеча по таблице А.23 ТСОО на 2026 г. (24 связи)")

    df_a18 = pd.read_csv(os.path.join(AN, "official_flow_links_A18.csv"))
    a18_val = df_a18[~df_a18["направлено_т"].isin(["нет данных", "", None]) & df_a18["направлено_т"].notna()].copy()
    add_table(doc, ["МО (ТСОО А.18)", "Поселение / район", "Направлено, т", "Объект", "Эксплуатант"], [[r["МО"] if pd.notna(r["МО"]) else "Архангельск", r["НП_район"] if pd.notna(r["НП_район"]) else "—", str(r["направлено_т"])[:10], str(r["объект"])[:34], str(r["эксплуатант"])[:30]] for _, r in a18_val.iterrows()], right_align_cols={2}, col_widths=[3.4, 3.6, 2.0, 4.0, 3.5], font_pt=7.5, caption="Таблица Е.5 — Действующие подтверждённые связки по таблице А.18 (строки с непустым объёмом)")

    doc.save(OUT_DOCX)
    return tracked_headings, len(doc._captioned_tables)


def resolve_pages_via_word(tracked, export_pdf=False):
    """Определяет точное число страниц и страницу старта каждого раздела через Word COM + опциональный PDF-эталон."""
    import json
    import subprocess
    import tempfile

    pdf_out = os.path.splitext(os.path.abspath(OUT_DOCX))[0] + ".pdf"
    with tempfile.TemporaryDirectory() as td:
        tjson = os.path.join(td, "targets.json")
        ojson = os.path.join(td, "pages.json")
        with open(tjson, "w", encoding="utf-8") as f:
            json.dump(list(tracked), f, ensure_ascii=False)
        pdf_ps = f"  $d.Fields.Update() | Out-Null; $d.ExportAsFixedFormat('{pdf_out}', 17);" if export_pdf else ""
        ps = (
            "$ErrorActionPreference='Stop';"
            f"$targets = Get-Content -Raw -Encoding UTF8 '{tjson}' | ConvertFrom-Json;"
            "$w = New-Object -ComObject Word.Application;"
            "$w.Visible = $false; $w.DisplayAlerts = 0;"
            "try {"
            f"  $d = $w.Documents.Open('{os.path.abspath(OUT_DOCX)}', $false, $true);"
            "  $d.Repaginate();"
            "  $tot = [int]$d.ComputeStatistics(2);"
            "  $map = @{};"
            "  foreach ($tgt in $targets) {"
            "    $r = $d.Content;"
            "    $f = $r.Find;"
            "    $f.ClearFormatting();"
            "    $f.MatchCase = $true;"
            "    $f.Wrap = 0;"
            "    $q = $tgt.Substring(0, [Math]::Min(200, $tgt.Length));"
            "    while ($f.Execute($q)) {"
            "      $pt = $r.Paragraphs.First.Range.Text.Trim();"
            "      if ($pt -eq $tgt) {"
            "        $map[$tgt] = [int]$r.Information(3);"
            "        break;"
            "      }"
            "      $r.Collapse(0) | Out-Null;"
            "    }"
            "  }"
            + pdf_ps +
            "  $d.Close($false);"
            f"  @{{total=$tot; map=$map}} | ConvertTo-Json -Depth 4 | Out-File -Encoding UTF8 '{ojson}';"
            "} finally {"
            "  $w.Quit();"
            "}"
        )
        subprocess.run(["powershell", "-NoProfile", "-Command", ps], check=True)
        with open(ojson, "r", encoding="utf-8-sig") as f:
            res = json.load(f)
        return res.get("map", {}), int(res.get("total", 0))


def main():
    tracked, n_tables = build_doc()
    print(f"Pass 1 saved ({n_tables} captioned tables). Resolving real page numbers via Word COM...", flush=True)
    pmap, total_p = resolve_pages_via_word(tracked, export_pdf=False)
    if pmap and total_p:
        build_doc(page_map=pmap, total_pages=total_p, n_tables_exact=n_tables)
        pmap2, total_p2 = resolve_pages_via_word(tracked, export_pdf=True)
        if pmap2 != pmap or total_p2 != total_p:
            build_doc(page_map=pmap2, total_pages=total_p2, n_tables_exact=n_tables)
            pmap, total_p = pmap2, total_p2
            pmap2, total_p2 = resolve_pages_via_word(tracked, export_pdf=True)
        print(
            f"Pass 2 verified + PDF exported: exact total_pages={total_p} (post-check={total_p2}), "
            f"captioned tables={n_tables}, TOC resolved={len(pmap)}/{len(tracked)}",
            flush=True,
        )
    else:
        print("Word COM unavailable — keeping Pass 1 DOCX.", flush=True)


if __name__ == "__main__":
    main()
