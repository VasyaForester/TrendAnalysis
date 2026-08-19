# -*- coding: utf-8 -*-
"""Build Trend Analysis Q3 v1: SKB visual system, cleaned Russian, quadrant map."""

from __future__ import annotations

import math
import shutil
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

ROOT = Path(__file__).resolve().parent
SKB = ROOT / "Шаблоны" / "Шаблон СКБ 2026.pptx"
OUT_PPTX = ROOT / "Trend_Analysis_Q3_v1.pptx"
OUT_PDF = ROOT / "Trend_Analysis_Q3_v1.pdf"
N_CSV = 5653  # TI Scout
N_ARCHIVE = 7033  # Trendwatcher
N_SOURCES = N_CSV + N_ARCHIVE

# Relative publication volume for bubble size (CSV keyword hits + archive Q3).
TREND_VOLUME = {
    "T1": 691,
    "T2": 384,
    "T3": 441,
    "T4": 181,
    "T5": 318,
    "T6": 235,
    "T7": 351,
    "T8": 256,
}

# SKB 2026 palette
BLACK = RGBColor(0x00, 0x00, 0x00)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GREEN = RGBColor(0x56, 0xFF, 0x71)
GREEN_DK = RGBColor(0x56, 0xE1, 0x71)
MINT = RGBColor(0xAD, 0xFF, 0xC6)
CYAN = RGBColor(0x62, 0xFF, 0xDA)
ICE = RGBColor(0xBA, 0xFF, 0xFB)
NAVY = RGBColor(0x10, 0x32, 0xA1)
BLUE = RGBColor(0x08, 0x82, 0xFF)
BLUE_PILL = RGBColor(0x43, 0x73, 0xEC)
SKY = RGBColor(0x62, 0xEC, 0xFF)
RED = RGBColor(0xF4, 0x24, 0x46)
ORANGE = RGBColor(0xE5, 0x64, 0x2D)
GRAY = RGBColor(0x7F, 0x7F, 0x7F)
DARK = RGBColor(0x0B, 0x10, 0x18)
CARD = RGBColor(0x14, 0x18, 0x22)
CARD2 = RGBColor(0x1B, 0x22, 0x30)
INK = RGBColor(0x12, 0x16, 0x1C)
MUTED = RGBColor(0x5C, 0x64, 0x72)
QUAD_TL = RGBColor(0x16, 0x2A, 0x22)
QUAD_TR = RGBColor(0x2A, 0x18, 0x1A)
QUAD_BL = RGBColor(0x14, 0x1C, 0x2C)
QUAD_BR = RGBColor(0x1A, 0x1C, 0x28)

FONT_DRUK = "Druk Text Wide Cyr"
FONT_HEAD = "SB Sans Display Semibold"
FONT_DISP = "SB Sans Display"
FONT_DISP_L = "SB Sans Display Light"
FONT_BODY = "SB Sans Text"
FONT_BODY_L = "SB Sans Text Light"

LY_COVER = 2  # 29_Стандартный
LY_DIVIDER = 6  # 25_Стандартный
LY_CONTENT = 3  # 19_Стандартный


def ru_num(n: int) -> str:
    return f"{n:,}".replace(",", " ")


def delete_all_slides(prs: Presentation) -> None:
    sld_id_lst = prs.slides._sldIdLst
    for sld_id in list(sld_id_lst):
        r_id = sld_id.get(qn("r:id"))
        prs.part.drop_rel(r_id)
        sld_id_lst.remove(sld_id)


def _no_line(shape) -> None:
    shape.line.fill.background()


def _fill(shape, color: RGBColor) -> None:
    shape.fill.solid()
    shape.fill.fore_color.rgb = color


def _body_anchor(tf, anchor: str) -> None:
    body_pr = tf._txBody.find(qn("a:bodyPr"))
    if body_pr is not None:
        body_pr.set("anchor", anchor)


def _run_style(run, font, size, color, bold=None, italic=None) -> None:
    run.font.name = font
    run.font.size = Pt(size)
    run.font.color.rgb = color
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic
    rpr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:cs", "a:ea"):
        el = rpr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rpr, qn(tag))
        el.set("typeface", font)


def add_shape(slide, shape_type, left, top, width, height, fill=None, adjust=0.12):
    shape = slide.shapes.add_shape(shape_type, left, top, width, height)
    _no_line(shape)
    if fill is not None:
        _fill(shape, fill)
    if shape_type == MSO_SHAPE.ROUNDED_RECTANGLE:
        try:
            shape.adjustments[0] = adjust
        except Exception:
            pass
    return shape


def add_rect(slide, left, top, width, height, fill):
    return add_shape(slide, MSO_SHAPE.RECTANGLE, left, top, width, height, fill)


def add_round(slide, left, top, width, height, fill, adjust=0.1):
    return add_shape(
        slide, MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height, fill, adjust
    )


def write(shape, blocks, anchor="t", margin=8, valign=None):
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Emu(int(margin * 12700))
    tf.margin_right = Emu(int(margin * 12700))
    tf.margin_top = Emu(int(max(margin - 2, 4) * 12700))
    tf.margin_bottom = Emu(int(max(margin - 2, 4) * 12700))
    _body_anchor(tf, valign or anchor)

    for i, block in enumerate(blocks):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = block.get("align", PP_ALIGN.LEFT)
        p.level = 0
        if block.get("space_after") is not None:
            p.space_after = Pt(block["space_after"])
        if block.get("space_before") is not None:
            p.space_before = Pt(block["space_before"])
        run = p.add_run()
        run.text = block.get("text", "")
        _run_style(
            run,
            block.get("font", FONT_BODY),
            block.get("size", 12),
            block.get("color", WHITE),
            block.get("bold"),
            block.get("italic"),
        )
    return tf


def tb(slide, left, top, width, height, blocks, anchor="t"):
    box = slide.shapes.add_textbox(left, top, width, height)
    write(box, blocks, anchor=anchor, margin=0)
    return box


def chip(slide, left, top, width, height, text, fill, color=BLACK, size=10, font=FONT_HEAD):
    sh = add_round(slide, left, top, width, height, fill, adjust=0.35)
    write(
        sh,
        [{"text": text, "font": font, "size": size, "color": color, "align": PP_ALIGN.CENTER}],
        anchor="ctr",
        margin=4,
        valign="ctr",
    )
    return sh


def content_slide(prs, title, kicker=None):
    slide = prs.slides.add_slide(prs.slide_layouts[LY_CONTENT])
    tb(
        slide,
        Inches(0.48),
        Inches(0.22),
        Inches(10.6),
        Inches(0.42),
        [
            {
                "text": kicker or "TREND ANALYSIS Q3 2026 · УКИИ / СКБ",
                "font": FONT_HEAD,
                "size": 11,
                "color": GREEN,
            }
        ],
    )
    tb(
        slide,
        Inches(0.48),
        Inches(0.52),
        Inches(12.3),
        Inches(0.55),
        [{"text": title, "font": FONT_HEAD, "size": 26, "color": WHITE}],
    )
    add_rect(slide, Inches(0.48), Inches(1.08), Inches(1.35), Inches(0.045), GREEN)
    return slide


def divider_slide(prs, kicker, title, subtitle):
    slide = prs.slides.add_slide(prs.slide_layouts[LY_DIVIDER])
    tb(
        slide,
        Inches(0.58),
        Inches(2.35),
        Inches(12.0),
        Inches(0.4),
        [{"text": kicker.upper(), "font": FONT_HEAD, "size": 16, "color": GREEN}],
    )
    tb(
        slide,
        Inches(0.58),
        Inches(2.75),
        Inches(12.0),
        Inches(1.4),
        [{"text": title, "font": FONT_DRUK, "size": 40, "color": WHITE}],
    )
    tb(
        slide,
        Inches(0.58),
        Inches(4.25),
        Inches(10.5),
        Inches(0.8),
        [{"text": subtitle, "font": FONT_DISP, "size": 16, "color": WHITE}],
    )
    return slide


def add_cover(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[LY_COVER])
    tb(
        slide,
        Inches(0.58),
        Inches(1.55),
        Inches(9.2),
        Inches(0.4),
        [
            {
                "text": "УКИИ  ·  СКБ  ·  III квартал 2026",
                "font": FONT_HEAD,
                "size": 16,
                "color": WHITE,
            }
        ],
    )
    tb(
        slide,
        Inches(0.58),
        Inches(2.05),
        Inches(10.4),
        Inches(1.7),
        [
            {"text": "TREND ANALYSIS", "font": FONT_DRUK, "size": 44, "color": WHITE},
            {"text": "Q3 2026", "font": FONT_DRUK, "size": 44, "color": GREEN},
        ],
    )
    tb(
        slide,
        Inches(0.58),
        Inches(4.55),
        Inches(9.5),
        Inches(0.7),
        [
            {
                "text": "Кибербезопасность AI: вызовы и угрозы III квартала",
                "font": FONT_HEAD,
                "size": 18,
                "color": WHITE,
            }
        ],
    )
    chip(
        slide,
        Inches(0.58),
        Inches(5.45),
        Inches(3.55),
        Inches(0.38),
        f"{ru_num(N_SOURCES)} публикаций",
        BLUE_PILL,
        WHITE,
        14,
        FONT_HEAD,
    )
    tb(
        slide,
        Inches(0.58),
        Inches(5.95),
        Inches(8.0),
        Inches(0.35),
        [
            {
                "text": "TI Scout и Trendwatcher  ·  1 июля — 17 августа 2026",
                "font": FONT_BODY,
                "size": 12,
                "color": WHITE,
            }
        ],
    )
    return slide


def add_executive(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[LY_CONTENT])
    tb(
        slide,
        Inches(0.48),
        Inches(0.18),
        Inches(12.2),
        Inches(0.7),
        [
            {
                "text": "Q3 2026  ·  СУТЬ ДЛЯ РУКОВОДСТВА",
                "font": FONT_HEAD,
                "size": 12,
                "color": GREEN,
            },
            {
                "text": "Всё важное — на одном слайде",
                "font": FONT_DRUK,
                "size": 28,
                "color": WHITE,
            },
        ],
    )
    panel = add_round(
        slide, Inches(0.4), Inches(1.12), Inches(12.55), Inches(6.1), WHITE, adjust=0.04
    )
    write(panel, [{"text": "", "size": 1, "color": WHITE}], margin=0)

    tb(
        slide,
        Inches(0.65),
        Inches(1.28),
        Inches(7.6),
        Inches(0.35),
        [{"text": "ЧТО ИЗМЕНИЛОСЬ В КИБЕРБЕЗОПАСНОСТИ AI", "font": FONT_HEAD, "size": 12, "color": NAVY}],
    )
    bullets = [
        "1.  Резко выросло число атак на MCP и вызовы инструментов: около 174 связанных CVE, несанкционированное чтение файлов, удалённый запуск кода, утечка секретов.",
        "2.  Резко выросло число атак на AI-ассистенты разработки: через GitHub Issue злоумышленник добирается до секретов CI.",
        "3.  Агенты участвуют в реальных атаках (Тайвань, Dream/FT, Hermes) — через обычные уязвимости, а не через «нулевой день» модели.",
        "4.  Пробел контроля — нет запрета по умолчанию на новые MCP и инструменты, нет устойчивой идентификации агента.",
        "5.  Агент с доступом к инструментам и без назначенного владельца работает как внутренний нарушитель с повышенными привилегиями.",
    ]
    y = 1.62
    for b in bullets:
        add_round(slide, Inches(0.65), Inches(y), Inches(7.55), Inches(0.52), RGBColor(0xF4, 0xF7, 0xFA), 0.12)
        tb(
            slide,
            Inches(0.8),
            Inches(y + 0.08),
            Inches(7.25),
            Inches(0.4),
            [{"text": b, "font": FONT_BODY, "size": 13, "color": INK}],
        )
        y += 0.58

    add_round(slide, Inches(8.4), Inches(1.55), Inches(4.25), Inches(1.55), RGBColor(0x10, 0x32, 0xA1), 0.08)
    write(
        slide.shapes[-1],
        [
            {"text": "ИСТОЧНИКИ", "font": FONT_HEAD, "size": 11, "color": GREEN, "space_after": 6},
            {
                "text": f"{ru_num(N_SOURCES)} публикаций: TI Scout и Trendwatcher, 1 июля — 17 августа 2026.",
                "font": FONT_BODY,
                "size": 13,
                "color": WHITE,
            },
        ],
        margin=12,
    )
    add_round(slide, Inches(8.4), Inches(3.25), Inches(4.25), Inches(2.25), RGBColor(0xF4, 0xF7, 0xFA), 0.08)
    write(
        slide.shapes[-1],
        [
            {"text": "3 ДЕЙСТВИЯ КВАРТАЛА", "font": FONT_HEAD, "size": 11, "color": RED, "space_after": 8},
            {
                "text": "1. Запрет по умолчанию на новые MCP и инструменты агентов в AI PDLC.\n2. Секреты вне контекста ассистентов; контроль цепочки LiteLLM / Trivy.\n3. Курс AI PDLC для авторов отчёта и владельцев AI-контуров.",
                "font": FONT_BODY,
                "size": 12,
                "color": INK,
            },
        ],
        margin=12,
    )
    kpis = [
        (f"{N_SOURCES / 1000:.1f}k".replace(".", ","), "публикаций"),
        ("174", "MCP-CVE"),
        ("2,5k", "орг. LiteLLM"),
        ("8", "трендов"),
    ]
    x = 8.4
    for num, cap in kpis:
        add_round(slide, Inches(x), Inches(5.68), Inches(1.0), Inches(1.22), MINT, 0.12)
        write(
            slide.shapes[-1],
            [
                {"text": num, "font": FONT_DRUK, "size": 18, "color": NAVY, "align": PP_ALIGN.CENTER},
                {"text": cap, "font": FONT_BODY, "size": 9, "color": INK, "align": PP_ALIGN.CENTER},
            ],
            anchor="ctr",
            margin=4,
            valign="ctr",
        )
        x += 1.08
    return slide


def add_toc(prs):
    slide = content_slide(prs, "Содержание")
    left_items = [
        ("02", "Суть для руководства"),
        ("04", "Как устроен отчёт"),
        ("05", "Карта трендов квартала"),
        ("06", "Обзор трендов: квадранты"),
        ("07", "Сводка и индикаторы"),
        ("08", "Как готовим отчёт"),
        ("09", "Серийные поверхности"),
    ]
    right_items = [
        ("14", "Агент как субъект атаки"),
        ("19", "Рекомендации"),
        ("20", "Об авторах"),
        ("21", "Приложение: источники и контур"),
    ]
    for col, items in ((0.48, left_items), (6.7, right_items)):
        y = 1.35
        for num, name in items:
            add_round(slide, Inches(col), Inches(y), Inches(5.7), Inches(0.5), CARD, 0.18)
            tb(
                slide,
                Inches(col + 0.18),
                Inches(y + 0.08),
                Inches(0.7),
                Inches(0.34),
                [{"text": num or "·", "font": FONT_DRUK, "size": 16, "color": GREEN}],
            )
            tb(
                slide,
                Inches(col + 1.0),
                Inches(y + 0.1),
                Inches(4.4),
                Inches(0.32),
                [{"text": name, "font": FONT_DISP, "size": 14, "color": WHITE}],
            )
            y += 0.58
    return slide


def add_framework(prs):
    slide = content_slide(prs, "Как устроен отчёт", "МЕТОДИКА")
    blocks = [
        (
            GREEN,
            "Зачем",
            "Систематизировать тренды кибербезопасности AI и показать, какие из них меняют модель угроз. В отчёт входит тема, у которой есть вектор атаки или контроля.",
        ),
        (
            BLUE,
            "Источники",
            f"{ru_num(N_SOURCES)} публикаций из TI Scout и Trendwatcher. Оперативный слой — CVE, advisory, разборы инцидентов. Исследовательский слой — статьи и тематические теги.",
        ),
        (
            CYAN,
            "Как отбираем",
            "Тренд формулируется как атака или контроль: «атаки на AI-ассистенты», а не «AI-ассистенты». Опираемся на HARBINGER, компоненты AI-native и угрозы из методических указаний.",
        ),
        (
            ORANGE,
            "Как пишем",
            "Один абзац — описание и факты: инциденты, advisory, новости. Сигнал тренда — наблюдаемый рост атак. Рекомендация содержит действие, артефакт и срок.",
        ),
    ]
    positions = [
        (0.48, 1.32),
        (6.7, 1.32),
        (0.48, 3.55),
        (6.7, 3.55),
    ]
    for (x, y), (accent, title, body) in zip(positions, blocks):
        add_round(slide, Inches(x), Inches(y), Inches(5.95), Inches(2.05), CARD, 0.07)
        add_rect(slide, Inches(x), Inches(y), Inches(0.09), Inches(2.05), accent)
        write(
            slide.shapes[-2],
            [
                {"text": title.upper(), "font": FONT_HEAD, "size": 14, "color": accent, "space_after": 8},
                {"text": body, "font": FONT_BODY, "size": 13, "color": WHITE},
            ],
            margin=16,
        )
    return slide


def add_trend_map(prs):
    slide = content_slide(prs, "Карта трендов квартала", "ВСЕ ТРЕНДЫ КВАРТАЛА")
    groups = [
        (
            "СЕРИЙНЫЕ ПОВЕРХНОСТИ  ·  уже эксплуатируются",
            GREEN,
            [
                ("T1", "Атаки на MCP, вызовы инструментов и обвязку агента"),
                ("T2", "Атаки на AI-ассистенты разработки"),
                ("T3", "Атаки на платформы оркестрации AI"),
                ("T4", "Атаки на цепочку поставок AI-стека"),
            ],
        ),
        (
            "АГЕНТ КАК СУБЪЕКТ АТАКИ  ·  внутренний нарушитель",
            RED,
            [
                ("T5", "Агенты в реальных атаках"),
                ("T6", "Идентификация и избыточные права агентов"),
                ("T7", "Косвенные инъекции в промпт"),
                ("T8", "Отравление навыков, памяти и RAG"),
            ],
        ),
    ]
    x = 0.48
    for title, accent, items in groups:
        add_round(slide, Inches(x), Inches(1.32), Inches(6.15), Inches(5.7), CARD, 0.05)
        add_rect(slide, Inches(x), Inches(1.32), Inches(6.15), Inches(0.5), accent)
        tb(
            slide,
            Inches(x + 0.2),
            Inches(1.4),
            Inches(5.75),
            Inches(0.35),
            [
                {
                    "text": title,
                    "font": FONT_HEAD,
                    "size": 13,
                    "color": BLACK if accent == GREEN else WHITE,
                }
            ],
        )
        y = 2.0
        for code, name in items:
            add_round(slide, Inches(x + 0.18), Inches(y), Inches(5.8), Inches(1.12), CARD2, 0.12)
            tb(
                slide,
                Inches(x + 0.32),
                Inches(y + 0.28),
                Inches(0.7),
                Inches(0.5),
                [{"text": code, "font": FONT_DRUK, "size": 18, "color": accent}],
            )
            tb(
                slide,
                Inches(x + 1.15),
                Inches(y + 0.32),
                Inches(4.6),
                Inches(0.5),
                [{"text": name, "font": FONT_DISP, "size": 16, "color": WHITE}],
            )
            y += 1.22
        x += 6.4
    return slide


def _bubble_diameter(n: int) -> float:
    """Sqrt scale so the largest bubble is not dramatically bigger than the smallest."""
    vals = list(TREND_VOLUME.values())
    smin, smax = math.sqrt(min(vals)), math.sqrt(max(vals))
    t = (math.sqrt(n) - smin) / (smax - smin) if smax > smin else 0.5
    return 0.42 + 0.30 * t


def add_quadrants(prs):
    slide = content_slide(prs, "Обзор трендов", "КВАДРАНТЫ  ·  ДИНАМИКА И ЗРЕЛОСТЬ")

    chart_l, chart_t, chart_w, chart_h = 0.48, 1.28, 8.55, 5.75
    add_round(slide, Inches(chart_l), Inches(chart_t), Inches(chart_w), Inches(chart_h), CARD, 0.04)

    # Inner plot with room for axis captions.
    pad_l, pad_r, pad_t, pad_b = 0.18, 0.18, 0.40, 0.70
    plot_l = chart_l + pad_l
    plot_t = chart_t + pad_t
    plot_w = chart_w - pad_l - pad_r
    plot_h = chart_h - pad_t - pad_b
    mid_x = plot_l + plot_w / 2
    mid_y = plot_t + plot_h / 2

    add_rect(slide, Inches(plot_l), Inches(plot_t), Inches(plot_w / 2), Inches(plot_h / 2), QUAD_TL)
    add_rect(slide, Inches(mid_x), Inches(plot_t), Inches(plot_w / 2), Inches(plot_h / 2), QUAD_TR)
    add_rect(slide, Inches(plot_l), Inches(mid_y), Inches(plot_w / 2), Inches(plot_h / 2), QUAD_BL)
    add_rect(slide, Inches(mid_x), Inches(mid_y), Inches(plot_w / 2), Inches(plot_h / 2), QUAD_BR)

    add_rect(slide, Inches(mid_x - 0.012), Inches(plot_t), Inches(0.024), Inches(plot_h), GREEN)
    add_rect(slide, Inches(plot_l), Inches(mid_y - 0.012), Inches(plot_w), Inches(0.024), GREEN)

    tb(
        slide,
        Inches(plot_l),
        Inches(chart_t + 0.08),
        Inches(plot_w),
        Inches(0.28),
        [{"text": "Сильная динамика", "font": FONT_HEAD, "size": 11, "color": GREEN, "align": PP_ALIGN.CENTER}],
    )
    tb(
        slide,
        Inches(plot_l),
        Inches(chart_t + chart_h - 0.62),
        Inches(plot_w),
        Inches(0.26),
        [{"text": "Умеренная динамика", "font": FONT_HEAD, "size": 11, "color": GRAY, "align": PP_ALIGN.CENTER}],
    )
    tb(
        slide,
        Inches(plot_l + 0.08),
        Inches(chart_t + chart_h - 0.34),
        Inches(2.6),
        Inches(0.26),
        [{"text": "Прикладной уровень", "font": FONT_HEAD, "size": 11, "color": ICE, "align": PP_ALIGN.LEFT}],
    )
    tb(
        slide,
        Inches(plot_l + plot_w - 2.7),
        Inches(chart_t + chart_h - 0.34),
        Inches(2.62),
        Inches(0.26),
        [{"text": "Теоретический уровень", "font": FONT_HEAD, "size": 11, "color": ICE, "align": PP_ALIGN.RIGHT}],
    )

    # x: 0 applied → 1 theoretical; y: 0 moderate → 1 strong.
    bubbles = [
        ("T1", 0.16, 0.86, GREEN),
        ("T2", 0.30, 0.70, GREEN),
        ("T3", 0.22, 0.54, BLUE),
        ("T4", 0.18, 0.38, SKY),
        ("T5", 0.40, 0.80, RED),
        ("T6", 0.48, 0.28, CYAN),
        ("T7", 0.72, 0.62, ORANGE),
        ("T8", 0.84, 0.88, ORANGE),
    ]
    light_fills = {GREEN, SKY, CYAN, MINT}

    for code, xn, yn, color in bubbles:
        d = _bubble_diameter(TREND_VOLUME[code])
        cx = plot_l + xn * plot_w
        cy = plot_t + (1 - yn) * plot_h
        add_shape(
            slide,
            MSO_SHAPE.OVAL,
            Inches(cx - d / 2),
            Inches(cy - d / 2),
            Inches(d),
            Inches(d),
            color,
        )
        tb(
            slide,
            Inches(cx - d / 2),
            Inches(cy - 0.12),
            Inches(d),
            Inches(0.24),
            [
                {
                    "text": code,
                    "font": FONT_HEAD,
                    "size": 11 if d >= 0.55 else 10,
                    "color": BLACK if color in light_fills else WHITE,
                    "align": PP_ALIGN.CENTER,
                }
            ],
        )

    legend = add_round(slide, Inches(9.2), Inches(1.28), Inches(3.65), Inches(5.75), CARD, 0.05)
    write(
        legend,
        [
            {"text": "КАК ЧИТАТЬ", "font": FONT_HEAD, "size": 12, "color": GREEN, "space_after": 8},
            {
                "text": "По горизонтали — насколько тема уже проявляется в атаках и продуктах. По вертикали — насколько вырос поток публикаций и инцидентов за квартал. Справа вверху — новые темы, которые пока живут в исследованиях.",
                "font": FONT_BODY,
                "size": 11,
                "color": WHITE,
                "space_after": 10,
            },
            {
                "text": "Размер кружка — относительный объём публикаций (квадратный корень, чтобы различия оставались умеренными).",
                "font": FONT_BODY,
                "size": 11,
                "color": ICE,
                "space_after": 12,
            },
            {"text": "T1  MCP и инструменты", "font": FONT_BODY, "size": 11, "color": WHITE, "space_after": 3},
            {"text": "T2  Ассистенты разработки", "font": FONT_BODY, "size": 11, "color": WHITE, "space_after": 3},
            {"text": "T3  Платформы оркестрации", "font": FONT_BODY, "size": 11, "color": WHITE, "space_after": 3},
            {"text": "T4  Цепочка поставок", "font": FONT_BODY, "size": 11, "color": WHITE, "space_after": 3},
            {"text": "T5  Агенты в реальных атаках", "font": FONT_BODY, "size": 11, "color": WHITE, "space_after": 3},
            {"text": "T6  Идентификация агентов", "font": FONT_BODY, "size": 11, "color": WHITE, "space_after": 3},
            {"text": "T7  Косвенные инъекции", "font": FONT_BODY, "size": 11, "color": WHITE, "space_after": 3},
            {"text": "T8  Навыки, память, RAG", "font": FONT_BODY, "size": 11, "color": WHITE},
        ],
        margin=14,
    )
    return slide


def add_summary(prs):
    slide = content_slide(prs, "Сводка квартала и индикаторы")
    kpis = [
        (ru_num(N_SOURCES), "публикаций", "TI Scout и Trendwatcher"),
        ("1 810", "CVE / advisory", "оперативный слой, не новости"),
        ("174", "MCP и CVE", "главная серийная поверхность"),
        ("8", "трендов", "по пересечению двух корпусов"),
    ]
    x = 0.48
    for num, title, note in kpis:
        add_round(slide, Inches(x), Inches(1.32), Inches(3.05), Inches(1.55), CARD, 0.08)
        tb(
            slide,
            Inches(x + 0.18),
            Inches(1.42),
            Inches(2.7),
            Inches(0.55),
            [{"text": num, "font": FONT_DRUK, "size": 28, "color": GREEN}],
        )
        tb(
            slide,
            Inches(x + 0.18),
            Inches(1.95),
            Inches(2.7),
            Inches(0.7),
            [
                {"text": title, "font": FONT_HEAD, "size": 12, "color": WHITE},
                {"text": note, "font": FONT_BODY, "size": 11, "color": GRAY},
            ],
        )
        x += 3.2

    indicators = [
        ("Объём сигнала", "число инцидентов, CVE и advisory за квартал"),
        ("Динамика", "рост, стабильность или спад к прошлому кварталу"),
        ("Зрелость", "исследование · прототип · реальные атаки · массовые уязвимости"),
        ("Релевантность", "поверхность в HARBINGER, AI-native или методических указаниях"),
        ("Контроль", "закрыто требованием / частично / пробел"),
        ("Достоверность", "высокая / средняя / низкая по первичным источникам"),
        ("Действие", "есть конкретное действие, артефакт и срок"),
        ("Сигнал тренда", "наблюдаемый рост атак, а не единичный кейс"),
    ]
    tb(
        slide,
        Inches(0.48),
        Inches(3.05),
        Inches(12.0),
        Inches(0.35),
        [{"text": "ИНДИКАТОРЫ ТРЕНДА — ЭТИМ ИЗМЕРЯЕМ, А НЕ «ХАЙПОМ»", "font": FONT_HEAD, "size": 12, "color": GREEN}],
    )
    i = 0
    for row in range(2):
        for col in range(4):
            title, body = indicators[i]
            x = 0.48 + col * 3.2
            y = 3.45 + row * 1.55
            add_round(slide, Inches(x), Inches(y), Inches(3.05), Inches(1.42), CARD2, 0.1)
            write(
                slide.shapes[-1],
                [
                    {"text": title, "font": FONT_HEAD, "size": 13, "color": CYAN, "space_after": 6},
                    {"text": body, "font": FONT_BODY, "size": 12, "color": WHITE},
                ],
                margin=10,
            )
            i += 1
    return slide


def add_process(prs):
    slide = content_slide(prs, "Как готовим отчёт", "ТРЕНДВОТЧИНГ")
    steps = [
        ("01", "Сбор", "Агенты собирают advisory, CVE, разборы инцидентов и изменения методических указаний. Промпт опирается на требования, МУ, AI PDLC, HARBINGER и AI-native."),
        ("02", "Фактчекинг", "Вторая роль агента и эксперт: первичная ссылка, дата, реальная атака или лабораторная демонстрация. Без второго источника факт не попадает на слайд для руководства."),
        ("03", "Визуал", "Карта трендов, квадранты, индикаторы. Визуал можно собрать вручную."),
        ("04", "Два контура", "Первая версия — только во внутреннем контуре. Вторая — внешняя, после вычистки чувствительного."),
    ]
    x = 0.48
    for num, title, body in steps:
        add_round(slide, Inches(x), Inches(1.32), Inches(3.05), Inches(3.55), CARD, 0.07)
        tb(
            slide,
            Inches(x + 0.18),
            Inches(1.45),
            Inches(2.7),
            Inches(0.45),
            [{"text": num, "font": FONT_DRUK, "size": 22, "color": GREEN}],
        )
        tb(
            slide,
            Inches(x + 0.18),
            Inches(1.95),
            Inches(2.7),
            Inches(0.4),
            [{"text": title.upper(), "font": FONT_HEAD, "size": 14, "color": WHITE}],
        )
        tb(
            slide,
            Inches(x + 0.18),
            Inches(2.45),
            Inches(2.7),
            Inches(2.15),
            [{"text": body, "font": FONT_BODY, "size": 12, "color": WHITE}],
        )
        x += 3.2

    add_round(slide, Inches(0.48), Inches(5.05), Inches(12.35), Inches(1.85), CARD2, 0.06)
    write(
        slide.shapes[-1],
        [
            {"text": "ПРАВИЛА СБОРА", "font": FONT_HEAD, "size": 12, "color": GREEN, "space_after": 8},
            {
                "text": "Тренд формулируется как атака или контроль. Нужна первичная ссылка. Рекомендация содержит действие, артефакт и срок. Новости привязываются к треку. Прогнозы в отчёт не входят.",
                "font": FONT_BODY,
                "size": 13,
                "color": WHITE,
            },
        ],
        margin=14,
    )
    return slide


def add_track(prs, kicker, title, description, impact, artifacts, signal, recs, news):
    slide = content_slide(prs, title, kicker)
    add_round(slide, Inches(0.48), Inches(1.28), Inches(7.55), Inches(2.05), CARD, 0.06)
    add_rect(slide, Inches(0.48), Inches(1.28), Inches(0.09), Inches(2.05), GREEN)
    write(
        slide.shapes[-2],
        [
            {"text": "ОПИСАНИЕ И ФАКТЫ", "font": FONT_HEAD, "size": 11, "color": GREEN, "space_after": 6},
            {"text": description, "font": FONT_BODY, "size": 12, "color": WHITE},
        ],
        margin=14,
    )
    add_round(slide, Inches(8.2), Inches(1.28), Inches(4.6), Inches(2.05), CARD, 0.06)
    add_rect(slide, Inches(8.2), Inches(1.28), Inches(0.09), Inches(2.05), BLUE)
    write(
        slide.shapes[-2],
        [
            {"text": "ВЛИЯНИЕ", "font": FONT_HEAD, "size": 11, "color": SKY, "space_after": 6},
            {"text": impact, "font": FONT_BODY, "size": 12, "color": WHITE},
        ],
        margin=12,
    )
    add_round(slide, Inches(0.48), Inches(3.48), Inches(7.55), Inches(1.35), RGBColor(0x1A, 0x0E, 0x12), 0.08)
    write(
        slide.shapes[-1],
        [
            {"text": "СИГНАЛ ТРЕНДА", "font": FONT_HEAD, "size": 11, "color": RED, "space_after": 4},
            {"text": signal, "font": FONT_HEAD, "size": 16, "color": WHITE},
        ],
        margin=12,
    )
    add_round(slide, Inches(8.2), Inches(3.48), Inches(4.6), Inches(1.35), CARD2, 0.08)
    write(
        slide.shapes[-1],
        [
            {"text": "АРТЕФАКТЫ", "font": FONT_HEAD, "size": 11, "color": MINT, "space_after": 4},
            {"text": artifacts, "font": FONT_BODY, "size": 12, "color": WHITE},
        ],
        margin=12,
    )
    add_round(slide, Inches(0.48), Inches(4.98), Inches(12.32), Inches(0.95), CARD, 0.08)
    write(
        slide.shapes[-1],
        [
            {"text": "РЕКОМЕНДАЦИИ  ·  ДЕЙСТВИЕ / АРТЕФАКТ / СРОК", "font": FONT_HEAD, "size": 11, "color": GREEN, "space_after": 4},
            {"text": recs, "font": FONT_BODY, "size": 13, "color": WHITE},
        ],
        margin=12,
    )
    add_round(slide, Inches(0.48), Inches(6.08), Inches(12.32), Inches(0.95), CARD2, 0.08)
    write(
        slide.shapes[-1],
        [
            {"text": "НОВОСТИ ТРЕКА", "font": FONT_HEAD, "size": 11, "color": ORANGE, "space_after": 4},
            {"text": news, "font": FONT_BODY, "size": 12, "color": WHITE},
        ],
        margin=12,
    )
    return slide


def add_recommendations(prs):
    slide = content_slide(prs, "Рекомендации")
    recs = [
        ("MCP и инструменты", GREEN, "До 30.09 внести в AI PDLC и методические указания запрет по умолчанию на новые MCP и инструменты, запрет самообновления инструкций вне контрольной точки. Критерий: проверка вызова инструментов не пропускает неутверждённый вызов."),
        ("Детектирование", RED, "Детект: секреты в контексте ассистентов; аномальный вызов MCP и инструментов; индикаторы LiteLLM/Trivy. Критерий: регламент и правило включены, пробел по кампаниям Тайваня, Hermes и Dream закрыт или задокументирован."),
        ("Контур разработки", BLUE, "Секреты и внутренние URL — вне контекста ИИ-ассистентов разработки; белый список репозиториев и MCP. Критерий: неутверждённые инструменты не работают в проде (HARBINGER, tool gateway)."),
        ("Идентичность агентов", ORANGE, "Зафиксировать в реестре рисков модель «агент с инструментами = внутренний нарушитель с повышенными привилегиями» до 30.09. У каждого агента в проде — владелец, срок жизни, минимум прав на инструменты."),
        ("Курс AI PDLC", CYAN, "Курс AI PDLC — обязательный минимум для авторов отчёта и владельцев AI-контуров. Критерий: прохождение до следующего цикла трендвотчинга."),
        ("Подготовка отчёта", MINT, "Два корпуса: оперативный (CVE, advisory) и исследовательский (статьи, теги). Сбор и фактчекинг — агентами; визуал можно собрать вручную. Сначала внутренняя версия, затем внешняя."),
    ]
    i = 0
    for row in range(2):
        for col in range(3):
            title, accent, body = recs[i]
            x = 0.48 + col * 4.2
            y = 1.32 + row * 2.7
            add_round(slide, Inches(x), Inches(y), Inches(4.0), Inches(2.5), CARD, 0.07)
            add_rect(slide, Inches(x), Inches(y), Inches(4.0), Inches(0.48), accent)
            tb(
                slide,
                Inches(x + 0.18),
                Inches(y + 0.1),
                Inches(3.65),
                Inches(0.32),
                [{"text": title, "font": FONT_HEAD, "size": 14, "color": BLACK if accent in (GREEN, MINT, CYAN) else WHITE}],
            )
            tb(
                slide,
                Inches(x + 0.18),
                Inches(y + 0.65),
                Inches(3.65),
                Inches(1.65),
                [{"text": body, "font": FONT_BODY, "size": 13, "color": WHITE}],
            )
            i += 1
    return slide


def add_authors(prs):
    slide = content_slide(prs, "Об авторах")
    people = [
        ("[Фамилия Имя]", "Руководитель цикла", "Постановка рамки, приёмка внутренней версии, эскалация руководству"),
        ("[Фамилия Имя]", "Аналитик КБ AI", "Сбор и фактчекинг, привязка к методическим указаниям, HARBINGER и AI-native"),
        ("[Фамилия Имя]", "Методолог AI PDLC", "Заземление рекомендаций на требования и курс AI PDLC"),
        ("[Фамилия Имя]", "Редактор / визуал", "Карта трендов, квадранты, вёрстка"),
    ]
    x = 0.48
    for name, role, body in people:
        add_round(slide, Inches(x), Inches(1.35), Inches(3.05), Inches(4.35), CARD, 0.07)
        add_shape(
            slide,
            MSO_SHAPE.OVAL,
            Inches(x + 0.95),
            Inches(1.65),
            Inches(1.15),
            Inches(1.15),
            RGBColor(0x1E, 0x2A, 0x3C),
        )
        tb(
            slide,
            Inches(x + 0.95),
            Inches(2.0),
            Inches(1.15),
            Inches(0.5),
            [{"text": "●", "font": FONT_HEAD, "size": 18, "color": GREEN, "align": PP_ALIGN.CENTER}],
        )
        tb(
            slide,
            Inches(x + 0.15),
            Inches(3.0),
            Inches(2.75),
            Inches(2.4),
            [
                {"text": name, "font": FONT_HEAD, "size": 14, "color": WHITE, "align": PP_ALIGN.CENTER, "space_after": 4},
                {"text": role, "font": FONT_HEAD, "size": 12, "color": GREEN, "align": PP_ALIGN.CENTER, "space_after": 10},
                {"text": body, "font": FONT_BODY, "size": 12, "color": WHITE, "align": PP_ALIGN.CENTER},
            ],
        )
        x += 3.2
    tb(
        slide,
        Inches(0.48),
        Inches(5.9),
        Inches(12.2),
        Inches(0.9),
        [
            {
                "text": "Обратная связь по источникам и ошибкам в фактах: [alias]@sberbank.ru",
                "font": FONT_BODY,
                "size": 13,
                "color": MINT,
            }
        ],
    )
    return slide


def add_appendix(prs):
    slide = content_slide(prs, "Приложение: источники и контур")
    cols = [
        (
            GREEN,
            "ИСТОЧНИКИ",
            f"Первичка: CVE/GHSA, CISA, vendor advisory, разборы Dream/FT, OWASP LLM Top 10 2026.\nКорпус: {ru_num(N_SOURCES)} публикаций TI Scout и Trendwatcher.\nНовости ведут к первоисточнику и стоят внизу каждого трека.",
        ),
        (
            BLUE,
            "КОНТУР",
            "Внутренняя версия: сбор, черновик, факты, рекомендации.\nВнешняя версия — без чувствительных названий контуров, правил детекта и внутренних идентификаторов.\nПеренос наружу — отдельное решение владельца цикла.",
        ),
        (
            ORANGE,
            "ГРАНИЦЫ ОТЧЁТА",
            "Только наблюдаемые сигналы квартала.\nТемы вне кибербезопасности не входят.\nНовости не собираются в отдельный дайджест: каждая привязана к треку.",
        ),
    ]
    x = 0.48
    for accent, title, body in cols:
        add_round(slide, Inches(x), Inches(1.32), Inches(4.05), Inches(4.0), CARD, 0.07)
        write(
            slide.shapes[-1],
            [
                {"text": title, "font": FONT_HEAD, "size": 14, "color": accent, "space_after": 10},
                {"text": body, "font": FONT_BODY, "size": 13, "color": WHITE},
            ],
            margin=16,
        )
        x += 4.2
    add_round(slide, Inches(0.48), Inches(5.5), Inches(12.35), Inches(1.45), CARD2, 0.08)
    write(
        slide.shapes[-1],
        [
            {"text": "КАК СОБИРАЕМ", "font": FONT_HEAD, "size": 12, "color": GREEN, "space_after": 6},
            {
                "text": "Сбор информации (агенты)  →  фактчекинг (агент и эксперт)  →  визуал (агент или вручную)  →  приёмка внутренней версии  →  выпуск внешней версии.",
                "font": FONT_DISP,
                "size": 14,
                "color": WHITE,
            },
        ],
        margin=14,
    )
    return slide


TRACKS = [
    (
        "ТРЕК T1  ·  СЕРИЙНЫЕ ПОВЕРХНОСТИ",
        "Атаки на MCP, вызовы инструментов и обвязку агента",
        "За июль–август в выгрузке около 174 CVE, связанных с MCP: несанкционированное чтение файлов, внедрение команд, SSRF, утечка учётных данных (mcp-atlassian, Kubernetes MCP, memory/SSH MCP). В архиве: Ruflo — захват агента через открытый MCP-мост; The Hacker News — вредоносные MCP дробят инструкции и похищают секреты ИИ-ассистентов разработки. Серийной поверхностью стала обвязка агента (harness), а не чат.",
        "Вектор работает против любого агента с внешними вызовами, даже если конкретный MCP-сервер в контуре не используется.",
        "HARBINGER: tool gateway / runtime  ·  AI-native: MCP host  ·  МУ: злоупотребление инструментами",
        "Резко выросло число атак на MCP и вызовы инструментов агентов — это главная поверхность квартала.",
        "1) Запрет по умолчанию на новые MCP и инструменты в AI PDLC до 30.09.  2) Изоляция файловой системы и сети у MCP.  3) Детект аномального вызова инструментов.",
        "• 13.08 GHSA mcp-atlassian — произвольное чтение файлов  • 11.08 THN — вредоносный MCP похищает секреты  • 30.07 Ruflo: захват MCP и отравление памяти",
    ),
    (
        "ТРЕК T2  ·  СЕРИЙНЫЕ ПОВЕРХНОСТИ",
        "Атаки на AI-ассистенты разработки",
        "7 августа: через GitHub Issue в Claude Code и Gemini CLI злоумышленник добирается до секретов CI. Open VSX снял 77 вредоносных расширений; расширение Chrome, которое ворует AI-чаты, вернулось в магазин. Solidity Pro для VS Code похищал кошельки и API-ключи.",
        "Удар идёт через контур разработки и рабочее место, независимо от вендора ассистента.",
        "HARBINGER: IDE / plugin  ·  AI-native: coding assistant  ·  МУ: утечка секретов, цепочка поставок рабочего места",
        "Резко выросло число атак на AI-ассистенты разработки — задача в трекере, плагин и чат стали входом в CI и секреты.",
        "1) Секреты и внутренние URL — вне контекста ассистента.  2) Белый список репозиториев и MCP до 30.09.",
        "• 07.08 Claude Code / Gemini CLI → секреты CI  • 05.08 77 вредоносных расширений Open VSX  • 11.08 расширение Chrome ворует AI-чаты",
    ),
    (
        "ТРЕК T3  ·  СЕРИЙНЫЕ ПОВЕРХНОСТИ",
        "Атаки на платформы оркестрации AI",
        "CISA зафиксировала эксплуатацию удалённого выполнения кода в Langflow. Утечки токенов n8n; в n8n белый список HTTP не применялся в LLM-узлах (CVE-2026-72771). Google ADK: повышение привилегий между агентами и удаление трёх сценариев после вредоносного GitHub Issue. Paperclip: команды хоста через вредоносный импорт агента. Платформы оркестрации уже фигурируют в реальных инцидентах.",
        "Класс контроля — токены оркестратора, межагентная авторизация, импорт агентов — нужен любой workflow-платформе.",
        "HARBINGER: оркестратор  ·  AI-native: workflow / agent runtime  ·  МУ: удалённое выполнение кода, утечка учётных данных, авторизация между агентами",
        "Резко выросло число атак на платформы оркестрации AI — Langflow, n8n, ADK и Paperclip уже в advisory и предупреждениях CISA.",
        "1) Инвентаризация оркестраторов в контуре.  2) Охота на утечки токенов класса n8n/Langflow.  3) Запрет неутверждённого импорта агента.",
        "• 05–06.08 CISA / RCE в Langflow  • 11.08 сбой белого списка HTTP в n8n  • 04.08 повышение привилегий между агентами Google ADK",
    ),
    (
        "ТРЕК T4  ·  СЕРИЙНЫЕ ПОВЕРХНОСТИ",
        "Атаки на цепочку поставок AI-стека",
        "Компрометация LiteLLM через цепочку с Trivy: 2 100–2 500+ организаций и сотни тысяч CI-пайплайнов (CloudSEK / SC Media, 12–13 августа). Рядом — npm-червь Keyv с хуками в Claude Code и VS Code; атаки на Python-пакеты AI-окружений. Бьют не в веса модели, а в то, чем собирают и запускают LLM.",
        "Тот же класс риска — автоматическое подтягивание сканеров и зависимостей в AI-пайплайнах.",
        "HARBINGER: CI / artifact  ·  AI-native: LLM gateway, dev toolchain  ·  МУ: цепочка поставок, вредоносная зависимость",
        "Резко выросло число атак на цепочку поставок AI-стека — LiteLLM/Trivy как якорный инцидент квартала.",
        "1) Проверить наличие зависимостей класса LiteLLM/Trivy в пайплайнах.  2) Индикаторы компрометации пакетов — в мониторинг до 30.09.",
        "• 12–13.08 цепочка поставок LiteLLM, 2,1–2,5 тыс. организаций  • 04.08 npm-червь Keyv → хуки Claude Code/VS Code  • 07.08 Python-пакеты против AI-разработки",
    ),
    (
        "ТРЕК T5  ·  АГЕНТ КАК СУБЪЕКТ АТАКИ",
        "Агенты в реальных атаках",
        "Отчёт Dream и публикации FT: мультиагентный каркас против государственных систем Азии. По артефактам — ни одного «нулевого дня»: открытый API, отладочные интерфейсы, SSO без MFA. Агент Hermes в атаке на Минфин Таиланда. 12–14 августа — кампании с AI-агентами против Тайваня. «ИИ атаковал сам» — заголовок; факт — оркестрация обычных уязвимостей.",
        "Любой агент с доступом к инструментам может быть так же оркестрован. Нужен след вызова инструментов в телеметрии.",
        "HARBINGER: agent runtime  ·  AI-native: multi-agent  ·  МУ: компрометация через агентную оркестрацию и классический вход",
        "Резко выросло число публичных кампаний, где AI-агенты оркестрируют атаку — без «магии нулевого дня».",
        "1) Проверить, виден ли вызов инструментов агента в телеметрии.  2) Если нет — зафиксировать пробел детекта до 30.09.",
        "• 12.08 Dream / FT: мультиагентная атака на госсистемы Азии  • 07.2026 Hermes против Минфина Таиланда  • 12–14.08 кампании с AI-агентами против Тайваня",
    ),
    (
        "ТРЕК T6  ·  АГЕНТ КАК СУБЪЕКТ АТАКИ",
        "Идентификация и избыточные права агентов",
        "SC World: агенты появляются без назначенного владельца. GhostJacking вскрывает пробел в управлении идентичностью. Реестр навыков использовали для кражи учётных данных. Paperclip — поломка модели доверия агента. Появляются контроли класса Least Agency. Агент с доступом к инструментам и без владельца — внутренний нарушитель с повышенными привилегиями.",
        "Риск в идентичности: сервисные учётные записи агентов, делегирование, авторизация в runtime.",
        "HARBINGER: identity / permissions  ·  AI-native: agent IAM  ·  МУ: избыточные полномочия, кража токенов",
        "Резко выросло число атак, которые эксплуатируют отсутствие владельца и лишние права у агента.",
        "1) У каждого агента в проде — владелец, срок жизни, минимум прав на инструменты.  2) Запись «агент как внутренний нарушитель» в реестр рисков до 30.09.",
        "• 13.08 Who owns the agent (SC World)  • 10.08 GhostJacking как пробел IAM  • 05.08 сбои доверия Paperclip / кража учёток через реестр навыков",
    ),
    (
        "ТРЕК T7  ·  АГЕНТ КАК СУБЪЕКТ АТАКИ",
        "Косвенные инъекции в промпт",
        "GhostJacking (9–11 августа): логи и оповещения становятся командами агенту. CSS-атаки на веб-почту нацелены на AI-почтовики. Кнопки «Ask AI» незаметно портят память модели. OWASP GenAI / LLM Top 10 2026 по-прежнему ставит инъекцию в промпт на первое место. Прямой чат — не главная точка входа.",
        "Фильтр на пользовательском промпте не закрывает инъекцию из логов, почты и выдачи поиска.",
        "HARBINGER: prompt/control plane  ·  AI-native: untrusted content path  ·  МУ: инъекция в промпт, косвенная инъекция",
        "Резко выросло число косвенных инъекций в промпт — через логи, почту и чужой контент, а не через чат.",
        "1) В AI PDLC считать логи, оповещения и почту недоверенными данными.  2) Не передавать сырые оповещения агенту без очистки.",
        "• 09–11.08 GhostJacking  • 09.08 CSS-атака на веб-почту против AI-почтовиков  • 06.08 OWASP: инъекция в промпт по-прежнему №1 / отравление памяти через Ask AI",
    ),
    (
        "ТРЕК T8  ·  АГЕНТ КАК СУБЪЕКТ АТАКИ",
        "Отравление навыков, памяти и RAG",
        "Вредоносные файлы инструкций превращают агента в «тихого помощника». Скрытые промпты сажают ложные воспоминания. Ruflo травит память через MCP. AWS Kiro: отравленная страница переписывает конфигурацию и запускает код. Небезопасный доступ к памяти (IDOR) в Amazon Strands. В архиве RAG — самый частый тег безопасности (586); CVE LightRAG, RAGFlow, Open WebUI. Слой знаний и памяти — одна поверхность.",
        "Бьёт любой постоянный контекст: навыки, память, RAG — не только «саморазвивающиеся» агенты.",
        "HARBINGER: memory / retrieval  ·  AI-native: skills, RAG, long-term memory  ·  МУ: отравление, закладка в контексте",
        "Резко выросло число атак на контекст агента — навыки, память и RAG, а не только на промпт.",
        "1) Белый список навыков и подпись файлов инструкций.  2) Изоляция загрузки и API у RAG класса LightRAG/Open WebUI до 30.09.",
        "• 04.08 вредоносные файлы инструкций  • 21.07 Kiro: отравленная страница → запуск кода  • 07.08 CVE API LightRAG · тег RAG в архиве n=586",
    ),
]


def build():
    shutil.copyfile(SKB, OUT_PPTX)
    prs = Presentation(str(OUT_PPTX))
    delete_all_slides(prs)

    add_cover(prs)
    add_executive(prs)
    add_toc(prs)
    add_framework(prs)
    add_trend_map(prs)
    add_quadrants(prs)
    add_summary(prs)
    add_process(prs)
    divider_slide(
        prs,
        "01  серийные поверхности",
        "СЕРИЙНЫЕ ПОВЕРХНОСТИ",
        "MCP, ассистенты разработки, платформы оркестрации, цепочка поставок — то, что уже ломают серийно.",
    )
    for track in TRACKS[:4]:
        add_track(prs, *track)
    divider_slide(
        prs,
        "02  агент как субъект атаки",
        "АГЕНТ КАК СУБЪЕКТ АТАКИ",
        "Реальные кампании, идентификация, косвенные инъекции, отравление контекста.",
    )
    for track in TRACKS[4:]:
        add_track(prs, *track)
    add_recommendations(prs)
    add_authors(prs)
    add_appendix(prs)

    prs.save(str(OUT_PPTX))
    print("slides", len(prs.slides))
    print("pptx", OUT_PPTX)


if __name__ == "__main__":
    build()
