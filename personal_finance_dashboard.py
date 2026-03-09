#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Генератор шаблона «Персональный финансовый дашборд»
Совместим с Microsoft Excel и Google Sheets
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import BarChart, PieChart, LineChart, Reference
from openpyxl.formatting.rule import FormulaRule, CellIsRule, Rule
from openpyxl.styles.differential import DifferentialStyle
from datetime import date

# ─── СПРАВОЧНИКИ ───────────────────────────────────────────────────────────────
EXPENSE_CATS = [
    "Жильё", "Продукты", "Транспорт", "Кафе и рестораны",
    "Здоровье", "Развлечения", "Одежда", "Подписки",
    "Путешествия", "Крупные покупки", "Прочее"
]
INCOME_CATS = ["Зарплата", "Премия", "Фриланс", "Бизнес", "Инвестиции", "Прочее"]
ALL_CATS    = EXPENSE_CATS + INCOME_CATS   # 17 категорий

MONTHS_RU = [
    "Январь","Февраль","Март","Апрель","Май","Июнь",
    "Июль","Август","Сентябрь","Октябрь","Ноябрь","Декабрь"
]

# ─── ЦВЕТА ─────────────────────────────────────────────────────────────────────
H_BG   = "1B3A5C"   # Тёмно-синий заголовок
H_FG   = "FFFFFF"
SH_BG  = "2E6DA4"   # Средний синий подзаголовок
GRN    = "1B5E20"   # Тёмно-зелёный
GRN_LT = "E8F5E9"   # Светло-зелёный
RED    = "B71C1C"   # Тёмно-красный
RED_LT = "FFCDD2"   # Светло-красный
ORG    = "E65100"   # Оранжевый
ORG_LT = "FFF3E0"
BLU_LT = "E3F2FD"   # Голубоватый
YEL_LT = "FFFDE7"   # Жёлтый
LBG    = "F5F7FA"   # Светлый фон
LBG2   = "EBF1F8"
ODD    = "F8FAFB"
EVN    = "FFFFFF"
BRD    = "D0D7DE"   # Граница
TXT    = "24292F"   # Тёмный текст
TXS    = "57606A"   # Серый текст

FMT_RUB  = '#,##0.00'
FMT_RUBN = '#,##0'
FMT_PCT  = '0.0%'
FMT_DATE = 'DD.MM.YYYY'

# ─── ХЕЛПЕРЫ СТИЛЕЙ ────────────────────────────────────────────────────────────
def _s(color=BRD, style='thin'):
    return Side(style=style, color=color)

def _b(color=BRD):
    s = _s(color)
    return Border(left=s, right=s, top=s, bottom=s)

def _f(color): return PatternFill("solid", fgColor=color)
def _a(h='left', v='center', wrap=False): return Alignment(horizontal=h, vertical=v, wrap_text=wrap)
def _font(bold=False, color=TXT, size=10, italic=False):
    return Font(bold=bold, color=color, size=size, italic=italic, name='Calibri')


def wc(ws, r, c, val=None, bold=False, fg=TXT, bg=EVN, sz=10,
       ha='left', fmt=None, brd=BRD, italic=False, wrap=False):
    """Установить значение и стиль ячейки."""
    cl = ws.cell(row=r, column=c)
    if val is not None:
        cl.value = val
    cl.font = _font(bold, fg, sz, italic)
    cl.fill = _f(bg)
    cl.alignment = _a(ha, wrap=wrap)
    if brd:
        cl.border = _b(brd)
    if fmt:
        cl.number_format = fmt
    return cl


def hd(ws, r, c, val, bg=H_BG, fg=H_FG, sz=11, ha='center', bold=True):
    """Ячейка-заголовок."""
    cl = ws.cell(row=r, column=c)
    if val is not None:
        cl.value = val
    cl.font = _font(bold, fg, sz)
    cl.fill = _f(bg)
    cl.alignment = _a(ha)
    cl.border = _b('888888')
    return cl


def title(ws, row, text, ncols, bg=H_BG, fg=H_FG, sz=14, h=35):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    cl = ws.cell(row=row, column=1)
    cl.value = text
    cl.font = _font(True, fg, sz)
    cl.fill = _f(bg)
    cl.alignment = _a('center')
    ws.row_dimensions[row].height = h


def subtitle(ws, row, text, ncols, bg=LBG2, fg=TXS, sz=9, h=20):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    cl = ws.cell(row=row, column=1)
    cl.value = text
    cl.font = _font(False, fg, sz, italic=True)
    cl.fill = _f(bg)
    cl.alignment = _a('left')
    ws.row_dimensions[row].height = h


# ═══════════════════════════════════════════════════════════════════════════════
# ЛИСТ 6: СПРАВОЧНИКИ
# ═══════════════════════════════════════════════════════════════════════════════
def create_spravochniki(wb):
    ws = wb.create_sheet("Справочники")
    ws.tab_color = "607D8B"

    title(ws, 1, "СПРАВОЧНИКИ — не изменяйте структуру этого листа", 8, bg="455A64", sz=12, h=30)
    ws.row_dimensions[2].height = 8

    # Типы (col A)
    hd(ws, 3, 1, "Тип операции", bg="455A64", sz=10)
    for i, t in enumerate(["доход", "расход"], 4):
        wc(ws, i, 1, t, bg=ODD if i % 2 == 0 else EVN)

    # Категории расходов (col C)
    hd(ws, 3, 3, "Категории расходов", bg=RED, sz=10)
    for i, cat in enumerate(EXPENSE_CATS, 4):
        wc(ws, i, 3, cat, bg=ODD if i % 2 == 0 else EVN)

    # Категории доходов (col E)
    hd(ws, 3, 5, "Категории доходов", bg=GRN, sz=10)
    for i, cat in enumerate(INCOME_CATS, 4):
        wc(ws, i, 5, cat, bg=ODD if i % 2 == 0 else EVN)

    # Все категории (col G) — для выпадающего списка операций
    hd(ws, 3, 7, "Все категории (служебный список)", bg=SH_BG, sz=10)
    for i, cat in enumerate(ALL_CATS, 4):
        wc(ws, i, 7, cat, bg=ODD if i % 2 == 0 else EVN)

    ws.row_dimensions[3].height = 25
    for col, w in [(1,20),(2,3),(3,24),(4,3),(5,22),(6,3),(7,30)]:
        ws.column_dimensions[get_column_letter(col)].width = w
    return ws


# ═══════════════════════════════════════════════════════════════════════════════
# ЛИСТ 2: ОПЕРАЦИИ
# ═══════════════════════════════════════════════════════════════════════════════
def create_operatsii(wb):
    ws = wb.create_sheet("Операции")
    ws.tab_color = "2196F3"

    title(ws, 1, "ЖУРНАЛ ОПЕРАЦИЙ", 8, sz=14)
    subtitle(ws, 2,
        "Заполняйте только: Дата | Тип | Категория | Сумма | Комментарий. "
        "Месяц, Год и Мес.№ — рассчитываются автоматически.", 8)

    headers   = ["Дата", "Тип", "Категория", "Сумма", "Комментарий", "Месяц", "Год", "Мес.№"]
    widths    = [14,      12,    24,           15,      30,            16,       8,     8]
    bg_cols   = [H_BG]*5 + [SH_BG]*3

    for i, (h, w, bg) in enumerate(zip(headers, widths, bg_cols), 1):
        hd(ws, 3, i, h, bg=bg)
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[3].height = 28

    # Validation: Тип
    dv_type = DataValidation(type="list", formula1='"доход,расход"', allow_blank=True,
                             showDropDown=False,
                             error="Выберите: доход или расход", errorTitle="Ошибка",
                             prompt="Выберите тип операции", promptTitle="Тип")
    ws.add_data_validation(dv_type)
    dv_type.sqref = "B4:B1003"

    # Validation: Категория (из Справочников, col G)
    dv_cat = DataValidation(type="list", formula1="Справочники!$G$4:$G$20",
                            allow_blank=True, showDropDown=False,
                            error="Выберите категорию из списка", errorTitle="Ошибка",
                            prompt="Выберите категорию", promptTitle="Категория")
    ws.add_data_validation(dv_cat)
    dv_cat.sqref = "C4:C1003"

    # 1000 строк с форматом и авто-формулами
    for r in range(4, 1004):
        rb = ODD if r % 2 == 0 else EVN
        ab = LBG  # auto-columns bg

        # A: Дата
        cl = ws.cell(row=r, column=1)
        cl.number_format = FMT_DATE; cl.fill = _f(rb); cl.border = _b()
        cl.alignment = _a('center')

        # B: Тип
        cl = ws.cell(row=r, column=2)
        cl.fill = _f(rb); cl.border = _b(); cl.alignment = _a('center')

        # C: Категория
        cl = ws.cell(row=r, column=3)
        cl.fill = _f(rb); cl.border = _b()

        # D: Сумма
        cl = ws.cell(row=r, column=4)
        cl.number_format = FMT_RUB; cl.fill = _f(rb); cl.border = _b()
        cl.alignment = _a('right')

        # E: Комментарий
        cl = ws.cell(row=r, column=5)
        cl.fill = _f(rb); cl.border = _b()

        # F: Месяц (auto)
        cl = ws.cell(row=r, column=6)
        cl.value = f'=IF(A{r}<>"",TEXT(A{r},"MMMM"),"")'
        cl.fill = _f(ab); cl.border = _b(); cl.alignment = _a('center')
        cl.font = _font(italic=True, color=TXS, size=9)

        # G: Год (auto)
        cl = ws.cell(row=r, column=7)
        cl.value = f'=IF(A{r}<>"",YEAR(A{r}),"")'
        cl.fill = _f(ab); cl.border = _b(); cl.alignment = _a('center')
        cl.font = _font(italic=True, color=TXS, size=9)

        # H: Мес.№ (auto helper)
        cl = ws.cell(row=r, column=8)
        cl.value = f'=IF(A{r}<>"",MONTH(A{r}),"")'
        cl.fill = _f(ab); cl.border = _b(); cl.alignment = _a('center')
        cl.font = _font(italic=True, color=TXS, size=9)

    ws.freeze_panes = 'A4'
    ws.auto_filter.ref = 'A3:H3'
    return ws


# ═══════════════════════════════════════════════════════════════════════════════
# ЛИСТ 3: БЮДЖЕТ
# ═══════════════════════════════════════════════════════════════════════════════
def create_byudzhet(wb):
    ws = wb.create_sheet("Бюджет")
    ws.tab_color = "4CAF50"

    title(ws, 1, "БЮДЖЕТ — план vs факт расходов", 6, bg=GRN)
    subtitle(ws, 2,
        "Введите план (колонка B). Установите месяц и год для анализа в ячейках D4 и F4.", 6)

    # Селектор периода
    ws.row_dimensions[4].height = 30
    ws.merge_cells('A4:B4')
    cl = ws['A4']; cl.value = "Анализируемый период:"
    cl.font = _font(True, H_FG, 10); cl.fill = _f(SH_BG)
    cl.alignment = _a('center'); cl.border = _b('888888')

    wc(ws, 4, 3, "Месяц (1-12):", bold=True, bg=LBG2, fg=H_BG)
    cl = ws.cell(row=4, column=4)
    cl.value = 3; cl.font = _font(True, GRN, 14)
    cl.fill = _f(GRN_LT); cl.border = _b(); cl.alignment = _a('center')
    cl.number_format = '0'

    wc(ws, 4, 5, "Год:", bold=True, bg=LBG2, fg=H_BG)
    cl = ws.cell(row=4, column=6)
    cl.value = 2026; cl.font = _font(True, GRN, 14)
    cl.fill = _f(GRN_LT); cl.border = _b(); cl.alignment = _a('center')
    cl.number_format = '0'

    ws.row_dimensions[5].height = 8

    # Заголовки таблицы
    h_labels = ["Категория", "План, ₽", "Факт, ₽", "Разница, ₽", "% плана", "Статус"]
    h_widths  = [26,          18,        18,          18,            12,        16]
    ws.row_dimensions[6].height = 26
    for i, (lbl, w) in enumerate(zip(h_labels, h_widths), 1):
        hd(ws, 6, i, lbl, bg=GRN)
        ws.column_dimensions[get_column_letter(i)].width = w

    # Строки категорий
    BUDGET_DEFAULTS = {
        "Жильё": 35000, "Продукты": 20000, "Транспорт": 5000,
        "Кафе и рестораны": 8000, "Здоровье": 5000, "Развлечения": 5000,
        "Одежда": 5000, "Подписки": 2000, "Путешествия": 10000,
        "Крупные покупки": 10000, "Прочее": 3000
    }
    for idx, cat in enumerate(EXPENSE_CATS):
        r = 7 + idx
        rb = ODD if idx % 2 == 0 else EVN

        wc(ws, r, 1, cat, bold=True, fg=H_BG, bg=rb)

        # B: Plan
        cl = ws.cell(row=r, column=2)
        cl.value = BUDGET_DEFAULTS.get(cat, 0)
        cl.font = _font(True, TXT, 11); cl.fill = _f(YEL_LT)
        cl.border = _b(); cl.alignment = _a('right'); cl.number_format = FMT_RUBN

        # C: Fact = SUMIFS
        cl = ws.cell(row=r, column=3)
        cl.value = (f'=SUMIFS(Операции!$D:$D,Операции!$B:$B,"расход",'
                    f'Операции!$C:$C,$A{r},Операции!$H:$H,$D$4,Операции!$G:$G,$F$4)')
        cl.fill = _f(rb); cl.border = _b(); cl.alignment = _a('right')
        cl.number_format = FMT_RUBN

        # D: Difference
        cl = ws.cell(row=r, column=4)
        cl.value = f'=B{r}-C{r}'
        cl.fill = _f(rb); cl.border = _b(); cl.alignment = _a('right')
        cl.number_format = FMT_RUBN

        # E: Percentage
        cl = ws.cell(row=r, column=5)
        cl.value = f'=IF(B{r}>0,C{r}/B{r},"")'
        cl.fill = _f(rb); cl.border = _b(); cl.alignment = _a('center')
        cl.number_format = FMT_PCT

        # F: Status
        cl = ws.cell(row=r, column=6)
        cl.value = f'=IF(B{r}=0,"",IF(C{r}>B{r},"⚠ Перерасход","✓ В рамках"))'
        cl.fill = _f(rb); cl.border = _b(); cl.alignment = _a('center')

    # Итого
    last = 7 + len(EXPENSE_CATS)
    ws.row_dimensions[last].height = 26
    for col in range(1, 7):
        ws.cell(row=last, column=col).fill = _f(H_BG)
        ws.cell(row=last, column=col).border = _b('888888')
        ws.cell(row=last, column=col).font = _font(True, H_FG, 11)
        ws.cell(row=last, column=col).alignment = _a('right')

    ws.cell(row=last, column=1).value = "ИТОГО:"
    ws.cell(row=last, column=1).alignment = _a('left')
    ws.cell(row=last, column=2).value = f'=SUM(B7:B{last-1})'
    ws.cell(row=last, column=2).number_format = FMT_RUBN
    ws.cell(row=last, column=3).value = f'=SUM(C7:C{last-1})'
    ws.cell(row=last, column=3).number_format = FMT_RUBN
    ws.cell(row=last, column=4).value = f'=B{last}-C{last}'
    ws.cell(row=last, column=4).number_format = FMT_RUBN
    ws.cell(row=last, column=5).value = f'=IF(B{last}>0,C{last}/B{last},"")'
    ws.cell(row=last, column=5).number_format = FMT_PCT

    # Условное форматирование: красный если факт > плана
    red_dxf = DifferentialStyle(
        fill=PatternFill("solid", fgColor=RED_LT),
        font=Font(bold=True, color=RED, name='Calibri')
    )
    ws.conditional_formatting.add(
        f'C7:C{last-1}',
        Rule(type='expression', formula=['$C7>$B7'], dxf=red_dxf)
    )
    ws.conditional_formatting.add(
        f'E7:E{last-1}',
        Rule(type='expression', formula=['$E7>1'], dxf=red_dxf)
    )

    ws.freeze_panes = 'A7'
    ws.row_dimensions[1].height = 32
    ws.row_dimensions[3].height = 8
    return ws


# ═══════════════════════════════════════════════════════════════════════════════
# ЛИСТ 4: АКТИВЫ И ДОЛГИ
# ═══════════════════════════════════════════════════════════════════════════════
def create_aktivy(wb):
    ws = wb.create_sheet("Активы и долги")
    ws.tab_color = "9C27B0"

    title(ws, 1, "АКТИВЫ И ДОЛГИ — чистый капитал", 6, bg="4A148C")
    subtitle(ws, 2, "Обновляйте суммы вручную раз в месяц для отслеживания динамики капитала.", 6)
    ws.row_dimensions[1].height = 32
    ws.row_dimensions[2].height = 20
    ws.row_dimensions[3].height = 8

    ASSETS_DATA = [
        ("Наличные", 50000),
        ("Банковские счета", 350000),
        ("Инвестиции", 200000),
        ("Криптовалюта", 80000),
        ("Недвижимость", 5000000),
        ("Автомобиль", 1200000),
        ("Прочие активы", 0),
    ]
    DEBTS_DATA = [
        ("Кредитная карта", 45000),
        ("Потребительский кредит", 0),
        ("Ипотека", 3500000),
        ("Займы", 0),
        ("Прочие долги", 0),
    ]

    # Ширины
    for col, w in [(1,26),(2,18),(3,4),(4,26),(5,18)]:
        ws.column_dimensions[get_column_letter(col)].width = w

    # АКТИВЫ (cols A-B)
    ws.merge_cells('A4:B4')
    cl = ws['A4']; cl.value = "АКТИВЫ"
    cl.font = _font(True, H_FG, 12); cl.fill = _f(GRN)
    cl.alignment = _a('center'); cl.border = _b('888888')
    ws.row_dimensions[4].height = 28

    hd(ws, 5, 1, "Актив", bg=GRN)
    hd(ws, 5, 2, "Сумма, ₽", bg=GRN)
    ws.row_dimensions[5].height = 24

    for i, (name, val) in enumerate(ASSETS_DATA):
        r = 6 + i
        wc(ws, r, 1, name, bg=ODD if i % 2 == 0 else EVN)
        wc(ws, r, 2, val, ha='right', fmt=FMT_RUBN, bg=ODD if i % 2 == 0 else EVN)

    assets_last = 6 + len(ASSETS_DATA)
    wc(ws, assets_last, 1, "ИТОГО АКТИВОВ:", bold=True, fg=H_FG, bg=GRN, brd='888888')
    cl = ws.cell(row=assets_last, column=2)
    cl.value = f'=SUM(B6:B{assets_last-1})'
    cl.font = _font(True, H_FG, 12); cl.fill = _f(GRN)
    cl.border = _b('888888'); cl.alignment = _a('right')
    cl.number_format = FMT_RUBN

    # ДОЛГИ (cols D-E)
    ws.merge_cells('D4:E4')
    cl = ws['D4']; cl.value = "ДОЛГИ"
    cl.font = _font(True, H_FG, 12); cl.fill = _f(RED)
    cl.alignment = _a('center'); cl.border = _b('888888')

    hd(ws, 5, 4, "Обязательство", bg=RED)
    hd(ws, 5, 5, "Сумма, ₽", bg=RED)

    for i, (name, val) in enumerate(DEBTS_DATA):
        r = 6 + i
        wc(ws, r, 4, name, bg=ODD if i % 2 == 0 else EVN)
        wc(ws, r, 5, val, ha='right', fmt=FMT_RUBN, bg=ODD if i % 2 == 0 else EVN)

    debts_last = 6 + len(DEBTS_DATA)
    wc(ws, debts_last, 4, "ИТОГО ДОЛГОВ:", bold=True, fg=H_FG, bg=RED, brd='888888')
    cl = ws.cell(row=debts_last, column=5)
    cl.value = f'=SUM(E6:E{debts_last-1})'
    cl.font = _font(True, H_FG, 12); cl.fill = _f(RED)
    cl.border = _b('888888'); cl.alignment = _a('right')
    cl.number_format = FMT_RUBN

    # ЧИСТЫЙ КАПИТАЛ
    r_net = max(assets_last, debts_last) + 2
    ws.row_dimensions[r_net].height = 8
    r_net += 1

    ws.merge_cells(start_row=r_net, start_column=1, end_row=r_net, end_column=5)
    cl = ws.cell(row=r_net, column=1)
    cl.value = "ЧИСТЫЙ КАПИТАЛ"
    cl.font = _font(True, H_FG, 13); cl.fill = _f("4A148C")
    cl.alignment = _a('center'); cl.border = _b('888888')
    ws.row_dimensions[r_net].height = 30
    r_net += 1

    summary = [
        ("Общие активы:", f'=B{assets_last}', GRN_LT, GRN),
        ("Общие долги:", f'=E{debts_last}', RED_LT, RED),
        ("Чистый капитал (Активы − Долги):", f'=B{assets_last}-E{debts_last}', BLU_LT, SH_BG),
    ]
    for label, formula, bg_l, bg_v in summary:
        ws.merge_cells(start_row=r_net, start_column=1, end_row=r_net, end_column=3)
        cl = ws.cell(row=r_net, column=1)
        cl.value = label; cl.font = _font(True, TXT, 11)
        cl.fill = _f(bg_l); cl.alignment = _a('left'); cl.border = _b()
        ws.merge_cells(start_row=r_net, start_column=4, end_row=r_net, end_column=5)
        cl = ws.cell(row=r_net, column=4)
        cl.value = formula; cl.font = _font(True, H_FG, 13)
        cl.fill = _f(bg_v); cl.alignment = _a('center'); cl.border = _b('888888')
        cl.number_format = FMT_RUBN
        ws.row_dimensions[r_net].height = 28
        r_net += 1

    return ws


# ═══════════════════════════════════════════════════════════════════════════════
# ЛИСТ 5: ФИНАНСОВАЯ ДИАГНОСТИКА
# ═══════════════════════════════════════════════════════════════════════════════
def create_diagnostika(wb):
    ws = wb.create_sheet("Финансовая диагностика")
    ws.tab_color = "FF6F00"

    title(ws, 1, "ФИНАНСОВАЯ ДИАГНОСТИКА", 5, bg="BF360C")
    subtitle(ws, 2, "Установите месяц и год. Значения рассчитываются автоматически по вашим операциям.", 5)
    ws.row_dimensions[1].height = 32; ws.row_dimensions[2].height = 20

    # Ширины
    for col, w in [(1,32),(2,20),(3,5),(4,20),(5,30)]:
        ws.column_dimensions[get_column_letter(col)].width = w

    # Период
    ws.row_dimensions[4].height = 30
    ws.merge_cells('A4:B4'); cl = ws['A4']
    cl.value = "Анализируемый период:"; cl.font = _font(True, H_FG, 10)
    cl.fill = _f(SH_BG); cl.alignment = _a('center'); cl.border = _b('888888')

    wc(ws, 4, 3, "·", bg=LBG2, brd=None)

    wc(ws, 4, 4, "Месяц (1-12):", bold=True, bg=LBG2, fg=H_BG)
    cl = ws.cell(row=4, column=5); cl.value = 3
    cl.font = _font(True, ORG, 14); cl.fill = _f(ORG_LT)
    cl.border = _b(); cl.alignment = _a('center')

    ws.row_dimensions[5].height = 8

    wc(ws, 6, 4, "Год:", bold=True, bg=LBG2, fg=H_BG)
    cl = ws.cell(row=6, column=5); cl.value = 2026
    cl.font = _font(True, ORG, 14); cl.fill = _f(ORG_LT)
    cl.border = _b(); cl.alignment = _a('center')
    ws.row_dimensions[6].height = 28

    ws.row_dimensions[7].height = 8

    # Секция 1: основные показатели
    ws.merge_cells('A8:E8')
    cl = ws['A8']; cl.value = "ОСНОВНЫЕ ПОКАЗАТЕЛИ ЗА ПЕРИОД"
    cl.font = _font(True, H_FG, 11); cl.fill = _f(H_BG)
    cl.alignment = _a('center'); cl.border = _b('888888')
    ws.row_dimensions[8].height = 26

    KPI_METRICS = [
        ("Доход за период, ₽",
         '=SUMIFS(Операции!$D:$D,Операции!$B:$B,"доход",Операции!$H:$H,$E$4,Операции!$G:$G,$E$6)',
         GRN_LT, FMT_RUBN,
         "Сумма всех доходов за выбранный месяц"),
        ("Расход за период, ₽",
         '=SUMIFS(Операции!$D:$D,Операции!$B:$B,"расход",Операции!$H:$H,$E$4,Операции!$G:$G,$E$6)',
         RED_LT, FMT_RUBN,
         "Сумма всех расходов за выбранный месяц"),
        ("Остаток (доход − расход), ₽",
         '=B9-B10',
         BLU_LT, FMT_RUBN,
         "Сколько денег осталось после расходов"),
        ("Процент накоплений",
         '=IF(B9>0,(B9-B10)/B9,0)',
         YEL_LT, FMT_PCT,
         "Доля дохода, которую удалось сохранить"),
        ("Средний расход в день, ₽",
         '=B10/30',
         LBG, FMT_RUBN,
         "Расход / 30 дней"),
    ]

    for i, (label, formula, bg, fmt, hint) in enumerate(KPI_METRICS):
        r = 9 + i
        ws.row_dimensions[r].height = 26
        wc(ws, r, 1, label, bold=True, fg=TXT, bg=bg)
        cl = ws.cell(row=r, column=2)
        cl.value = formula; cl.font = _font(True, TXT, 12)
        cl.fill = _f(bg); cl.border = _b(); cl.alignment = _a('center')
        cl.number_format = fmt
        wc(ws, r, 3, "", bg=EVN, brd=None)
        wc(ws, r, 4, "", bg=EVN, brd=None)
        wc(ws, r, 5, hint, italic=True, fg=TXS, bg=EVN, sz=9, wrap=True)

    ws.row_dimensions[14].height = 8

    # Секция 2: финансовая подушка
    ws.merge_cells('A15:E15')
    cl = ws['A15']; cl.value = "ФИНАНСОВАЯ ПОДУШКА"
    cl.font = _font(True, H_FG, 11); cl.fill = _f(SH_BG)
    cl.alignment = _a('center'); cl.border = _b('888888')
    ws.row_dimensions[15].height = 26

    CUSHION = [
        ("Общие активы, ₽",
         "='Активы и долги'!B13",
         GRN_LT, FMT_RUBN,
         "Из листа «Активы и долги»"),
        ("Среднемесячные расходы, ₽",
         '=IFERROR(SUMIFS(Операции!$D:$D,Операции!$B:$B,"расход",Операции!$G:$G,$E$6)/12,B10)',
         RED_LT, FMT_RUBN,
         "Расходы за год / 12 (или расходы за период)"),
        ("Месяцев без дохода",
         '=IFERROR(B16/B17,0)',
         YEL_LT, '#,##0.0',
         "Как долго хватит активов без дохода"),
    ]

    for i, (label, formula, bg, fmt, hint) in enumerate(CUSHION):
        r = 16 + i
        ws.row_dimensions[r].height = 26
        wc(ws, r, 1, label, bold=True, fg=TXT, bg=bg)
        cl = ws.cell(row=r, column=2)
        cl.value = formula; cl.font = _font(True, TXT, 12)
        cl.fill = _f(bg); cl.border = _b(); cl.alignment = _a('center')
        cl.number_format = fmt
        wc(ws, r, 5, hint, italic=True, fg=TXS, bg=EVN, sz=9, wrap=True)

    ws.row_dimensions[19].height = 8

    # Секция 3: Индикатор здоровья
    ws.merge_cells('A20:E20')
    cl = ws['A20']; cl.value = "ИНДИКАТОР ФИНАНСОВОГО ЗДОРОВЬЯ"
    cl.font = _font(True, H_FG, 11); cl.fill = _f("1A237E")
    cl.alignment = _a('center'); cl.border = _b('888888')
    ws.row_dimensions[20].height = 26

    # Формула статуса
    ws.merge_cells('A21:C21')
    cl = ws['A21']; cl.value = "Статус накоплений:"
    cl.font = _font(True, TXT, 11); cl.fill = _f(LBG2); cl.alignment = _a('left'); cl.border = _b()
    ws.row_dimensions[21].height = 32

    ws.merge_cells('D21:E21')
    cl = ws['D21']
    cl.value = ('=IF(B12<0.05,"🔴 Плохо (< 5%) — срочно сократите расходы",'
                'IF(B12<0.20,"🟡 Нормально (5–20%) — есть куда расти",'
                '"🟢 Отлично (> 20%) — вы на правильном пути!"))')
    cl.font = _font(True, TXT, 11); cl.fill = _f(LBG2)
    cl.alignment = _a('center', wrap=True); cl.border = _b('888888')

    ws.merge_cells('A22:E22')
    cl = ws['A22']
    cl.value = ("Рекомендация: стремитесь к накоплению 20% от дохода (правило 50/30/20). "
                "< 5% — тревожный сигнал, нужно оптимизировать расходы.")
    cl.font = _font(False, TXS, 9, italic=True); cl.fill = _f(LBG)
    cl.alignment = _a('left', wrap=True); cl.border = _b()
    ws.row_dimensions[22].height = 32

    return ws


# ═══════════════════════════════════════════════════════════════════════════════
# ЛИСТ 1: ДАШБОРД
# ═══════════════════════════════════════════════════════════════════════════════
def create_dashboard(wb):
    ws = wb.create_sheet("Дашборд")
    ws.tab_color = "1565C0"

    # Ширины колонок
    col_widths = {1:2, 2:16, 3:16, 4:2, 5:16, 6:16, 7:2,
                  8:14, 9:14, 10:14, 11:14, 12:14, 13:14, 14:14}
    for col, w in col_widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w

    # Заголовок
    ws.merge_cells('A1:N1')
    cl = ws['A1']; cl.value = "ПЕРСОНАЛЬНЫЙ ФИНАНСОВЫЙ ДАШБОРД"
    cl.font = _font(True, H_FG, 18); cl.fill = _f(H_BG)
    cl.alignment = _a('center'); cl.border = _b('888888')
    ws.row_dimensions[1].height = 45

    ws.merge_cells('A2:N2')
    cl = ws['A2']
    cl.value = "Все показатели рассчитываются автоматически по данным листа «Операции»"
    cl.font = _font(False, TXS, 9, italic=True); cl.fill = _f(LBG2)
    cl.alignment = _a('center')
    ws.row_dimensions[2].height = 18

    ws.row_dimensions[3].height = 8

    # ПЕРИОД (row 4)
    ws.row_dimensions[4].height = 30
    ws.merge_cells('B4:C4')
    cl = ws['B4']; cl.value = "Период анализа:"
    cl.font = _font(True, H_FG, 10); cl.fill = _f(SH_BG)
    cl.alignment = _a('center'); cl.border = _b('888888')

    wc(ws, 4, 5, "Месяц (1-12):", bold=True, bg=LBG2, fg=H_BG, ha='center')
    cl = ws.cell(row=4, column=6); cl.value = 3
    cl.font = _font(True, "1565C0", 16); cl.fill = _f(BLU_LT)
    cl.border = _b(); cl.alignment = _a('center'); cl.number_format = '0'

    wc(ws, 4, 7, "Год:", bold=True, bg=LBG2, fg=H_BG, ha='center')
    cl = ws.cell(row=4, column=8); cl.value = 2026
    cl.font = _font(True, "1565C0", 16); cl.fill = _f(BLU_LT)
    cl.border = _b(); cl.alignment = _a('center'); cl.number_format = '0'

    ws.row_dimensions[5].height = 8

    # ─── KPI КАРТОЧКИ ─────────────────────────────────────────────────────────
    # Row 6-7: Доход | Расход
    # Row 8: spacer
    # Row 9-10: Остаток | % накоплений

    def kpi(ws, r, c1, c2, label, formula, bg_label, bg_value, fmt=FMT_RUBN, fg_val=TXT):
        ws.row_dimensions[r].height = 24
        ws.row_dimensions[r+1].height = 36
        ws.merge_cells(start_row=r,   start_column=c1, end_row=r,   end_column=c2)
        ws.merge_cells(start_row=r+1, start_column=c1, end_row=r+1, end_column=c2)
        cl = ws.cell(row=r, column=c1)
        cl.value = label; cl.font = _font(False, TXS, 9)
        cl.fill = _f(bg_label); cl.alignment = _a('center'); cl.border = _b()
        cl = ws.cell(row=r+1, column=c1)
        cl.value = formula; cl.font = _font(True, fg_val, 18)
        cl.fill = _f(bg_value); cl.alignment = _a('center'); cl.border = _b()
        cl.number_format = fmt

    # Доход (B6:C7) — значение попадает в строку r+1=7, столбец B
    kpi(ws, 6, 2, 3, "ДОХОД за месяц",
        '=SUMIFS(Операции!$D:$D,Операции!$B:$B,"доход",Операции!$H:$H,$F$4,Операции!$G:$G,$H$4)',
        GRN_LT, GRN_LT, fg_val=GRN)
    # Расход (E6:F7) — значение попадает в строку r+1=7, столбец E
    kpi(ws, 6, 5, 6, "РАСХОД за месяц",
        '=SUMIFS(Операции!$D:$D,Операции!$B:$B,"расход",Операции!$H:$H,$F$4,Операции!$G:$G,$H$4)',
        RED_LT, RED_LT, fg_val=RED)

    ws.row_dimensions[8].height = 6

    # Остаток (B9:C10) — доход B7 минус расход E7
    kpi(ws, 9, 2, 3, "ОСТАТОК",
        '=B7-E7',
        BLU_LT, BLU_LT, fg_val="1565C0")
    # % накоплений (E9:F10)
    kpi(ws, 9, 5, 6, "% НАКОПЛЕНИЙ",
        '=IF(B7>0,(B7-E7)/B7,0)',
        YEL_LT, YEL_LT, fmt=FMT_PCT, fg_val=ORG)

    ws.row_dimensions[11].height = 8

    # ─── ТОП-5 РАСХОДОВ ──────────────────────────────────────────────────────
    ws.merge_cells('B12:F12')
    cl = ws['B12']; cl.value = "ТОП-5 КАТЕГОРИЙ РАСХОДОВ"
    cl.font = _font(True, H_FG, 11); cl.fill = _f(H_BG)
    cl.alignment = _a('center'); cl.border = _b('888888')
    ws.row_dimensions[12].height = 26

    hd(ws, 13, 2, "#", bg=SH_BG, sz=10)
    hd(ws, 13, 3, "Категория", bg=SH_BG, sz=10)
    hd(ws, 13, 5, "Сумма, ₽", bg=SH_BG, sz=10)
    ws.merge_cells('C13:D13')
    ws.row_dimensions[13].height = 22

    # Вспомогательная таблица категорий (строки 60-70, скрытые)
    # Сюда запишем все категории и их суммы за период
    cat_start = 60
    for i, cat in enumerate(EXPENSE_CATS):
        r = cat_start + i
        ws.cell(row=r, column=1).value = cat
        ws.cell(row=r, column=2).value = (
            f'=SUMIFS(Операции!$D:$D,Операции!$B:$B,"расход",'
            f'Операции!$C:$C,A{r},Операции!$H:$H,$F$4,Операции!$G:$G,$H$4)')
        ws.row_dimensions[r].height = 0  # Скрыть

    # TOP-5 строки 14-18
    TOP5_COLORS = [ORG_LT, YEL_LT, LBG, LBG, LBG]
    for rank in range(1, 6):
        r = 13 + rank
        ws.row_dimensions[r].height = 24
        wc(ws, r, 2, rank, ha='center', bg=TOP5_COLORS[rank-1], bold=True)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
        cl = ws.cell(row=r, column=3)
        cl.value = (f'=IFERROR(INDEX($A$60:$A${cat_start+len(EXPENSE_CATS)-1},'
                    f'MATCH(LARGE($B$60:$B${cat_start+len(EXPENSE_CATS)-1},{rank}),'
                    f'$B$60:$B${cat_start+len(EXPENSE_CATS)-1},0)),"")')
        cl.font = _font(False, TXT, 10); cl.fill = _f(TOP5_COLORS[rank-1])
        cl.alignment = _a('left'); cl.border = _b()
        cl = ws.cell(row=r, column=5)
        cl.value = f'=IFERROR(LARGE($B$60:$B${cat_start+len(EXPENSE_CATS)-1},{rank}),"")'
        cl.font = _font(True, TXT, 10); cl.fill = _f(TOP5_COLORS[rank-1])
        cl.alignment = _a('right'); cl.border = _b()
        cl.number_format = FMT_RUBN

    ws.row_dimensions[19].height = 8

    # ─── ВСПОМОГАТЕЛЬНЫЕ ДАННЫЕ ДЛЯ ГРАФИКОВ (строки 70-85) ─────────────────
    chart_start = 70
    # Заголовки
    ws.cell(row=chart_start, column=1).value = "Месяц"
    ws.cell(row=chart_start, column=2).value = "Доход"
    ws.cell(row=chart_start, column=3).value = "Расход"
    ws.cell(row=chart_start, column=4).value = "Накопления"

    for i, mn in enumerate(MONTHS_RU):
        r = chart_start + 1 + i
        ws.cell(row=r, column=1).value = mn
        m = i + 1
        ws.cell(row=r, column=2).value = (
            f'=SUMIFS(Операции!$D:$D,Операции!$B:$B,"доход",'
            f'Операции!$H:$H,{m},Операции!$G:$G,$H$4)')
        ws.cell(row=r, column=3).value = (
            f'=SUMIFS(Операции!$D:$D,Операции!$B:$B,"расход",'
            f'Операции!$H:$H,{m},Операции!$G:$G,$H$4)')
        ws.cell(row=r, column=4).value = (
            f'=B{chart_start+1+i}-C{chart_start+1+i}')
        ws.row_dimensions[r].height = 0  # Скрыть

    ws.row_dimensions[chart_start].height = 0

    # ─── ГРАФИКИ ──────────────────────────────────────────────────────────────
    # 1. Столбчатый: Доход vs Расход по месяцам
    bar = BarChart()
    bar.type = "col"
    bar.grouping = "clustered"
    bar.title = "Доход vs Расход по месяцам"
    bar.y_axis.title = "Сумма, ₽"
    bar.x_axis.title = "Месяц"
    bar.style = 10
    bar.width = 22; bar.height = 14

    cats_ref = Reference(ws, min_col=1, min_row=chart_start+1,
                         max_row=chart_start+12)
    income_ref = Reference(ws, min_col=2, min_row=chart_start,
                           max_row=chart_start+12)
    expense_ref = Reference(ws, min_col=3, min_row=chart_start,
                            max_row=chart_start+12)

    bar.add_data(income_ref, titles_from_data=True)
    bar.add_data(expense_ref, titles_from_data=True)
    bar.set_categories(cats_ref)
    bar.series[0].graphicalProperties.solidFill = "27AE60"
    bar.series[1].graphicalProperties.solidFill = "E74C3C"
    ws.add_chart(bar, "H3")

    # 2. Круговой: Расходы по категориям (за весь период)
    # Вспомогательная таблица категорий (строки 85-97)
    pie_start = 85
    ws.cell(row=pie_start, column=1).value = "Категория"
    ws.cell(row=pie_start, column=2).value = "Сумма"
    for i, cat in enumerate(EXPENSE_CATS):
        r = pie_start + 1 + i
        ws.cell(row=r, column=1).value = cat
        ws.cell(row=r, column=2).value = (
            f'=SUMIFS(Операции!$D:$D,Операции!$B:$B,"расход",'
            f'Операции!$C:$C,A{r})')
        ws.row_dimensions[r].height = 0
    ws.row_dimensions[pie_start].height = 0

    pie = PieChart()
    pie.title = "Расходы по категориям"
    pie.style = 10
    pie.width = 22; pie.height = 14

    pie_cats = Reference(ws, min_col=1, min_row=pie_start+1,
                         max_row=pie_start+len(EXPENSE_CATS))
    pie_data = Reference(ws, min_col=2, min_row=pie_start,
                         max_row=pie_start+len(EXPENSE_CATS))
    pie.add_data(pie_data, titles_from_data=True)
    pie.set_categories(pie_cats)
    ws.add_chart(pie, "H20")

    # 3. Линейный: Накопления по месяцам
    line = LineChart()
    line.title = "Динамика накоплений по месяцам"
    line.y_axis.title = "Накопления, ₽"
    line.x_axis.title = "Месяц"
    line.style = 10
    line.width = 22; line.height = 14

    sav_ref = Reference(ws, min_col=4, min_row=chart_start,
                        max_row=chart_start+12)
    line.add_data(sav_ref, titles_from_data=True)
    line.set_categories(cats_ref)
    line.series[0].graphicalProperties.line.solidFill = "1565C0"
    ws.add_chart(line, "H37")

    ws.freeze_panes = 'A5'
    return ws


# ═══════════════════════════════════════════════════════════════════════════════
# ЛИСТ 7: ДЕМО
# ═══════════════════════════════════════════════════════════════════════════════
DEMO_DATA = [
    # Январь 2026
    (date(2026,1,5),  "доход",  "Зарплата",         150000, "Зарплата январь 2026"),
    (date(2026,1,10), "расход", "Жильё",              35000, "Аренда квартиры"),
    (date(2026,1,10), "расход", "Транспорт",           2800, "Метро — месячный"),
    (date(2026,1,11), "расход", "Продукты",            8500, "Пятёрочка"),
    (date(2026,1,13), "расход", "Кафе и рестораны",    3200, "Обед с коллегами"),
    (date(2026,1,15), "расход", "Подписки",            1299, "Яндекс.Плюс + Spotify"),
    (date(2026,1,17), "расход", "Продукты",            6700, "Ашан — закупка"),
    (date(2026,1,18), "расход", "Кафе и рестораны",    1900, "Кофейня"),
    (date(2026,1,20), "расход", "Здоровье",            4500, "Визит к врачу"),
    (date(2026,1,22), "расход", "Развлечения",         3600, "Кино + бар"),
    (date(2026,1,24), "доход",  "Фриланс",            30000, "Проект — веб-дизайн"),
    (date(2026,1,25), "расход", "Одежда",              8900, "Зимние ботинки"),
    (date(2026,1,27), "расход", "Продукты",            5200, "Пятёрочка"),
    (date(2026,1,28), "расход", "Кафе и рестораны",    2100, "Ужин с семьёй"),
    (date(2026,1,30), "расход", "Прочее",              1500, "Мелкие расходы"),
    # Февраль 2026
    (date(2026,2,5),  "доход",  "Зарплата",           150000, "Зарплата февраль 2026"),
    (date(2026,2,7),  "доход",  "Премия",              20000, "Квартальная премия"),
    (date(2026,2,10), "расход", "Жильё",               35000, "Аренда квартиры"),
    (date(2026,2,10), "расход", "Транспорт",            2800, "Метро"),
    (date(2026,2,11), "расход", "Продукты",             9200, "Пятёрочка + Ашан"),
    (date(2026,2,13), "расход", "Кафе и рестораны",     4500, "14 февраля — ужин"),
    (date(2026,2,14), "расход", "Одежда",               5600, "Подарок"),
    (date(2026,2,15), "расход", "Подписки",             1299, "Яндекс.Плюс"),
    (date(2026,2,17), "расход", "Продукты",             7800, "Ашан — запасы"),
    (date(2026,2,19), "расход", "Здоровье",             2800, "Аптека"),
    (date(2026,2,20), "расход", "Развлечения",          4200, "Боулинг с друзьями"),
    (date(2026,2,22), "расход", "Кафе и рестораны",     2600, "Кофейни"),
    (date(2026,2,25), "расход", "Прочее",               2200, "Канцтовары"),
    (date(2026,2,26), "доход",  "Инвестиции",           8500, "Дивиденды"),
    (date(2026,2,28), "расход", "Путешествия",         15000, "Авиабилеты на март"),
    # Март 2026
    (date(2026,3,1),  "расход", "Жильё",               35000, "Аренда квартиры"),
    (date(2026,3,5),  "доход",  "Зарплата",            150000, "Зарплата март 2026"),
    (date(2026,3,7),  "расход", "Транспорт",             2800, "Метро"),
    (date(2026,3,9),  "расход", "Продукты",              8100, "Пятёрочка"),
    (date(2026,3,10), "расход", "Кафе и рестораны",      2900, "Бизнес-ланчи"),
    (date(2026,3,11), "расход", "Подписки",              1299, "Яндекс.Плюс"),
    (date(2026,3,12), "расход", "Здоровье",              6500, "Стоматолог"),
    (date(2026,3,14), "расход", "Путешествия",          45000, "Отель + экскурсии"),
    (date(2026,3,15), "расход", "Продукты",              5500, "Ашан"),
    (date(2026,3,17), "расход", "Развлечения",           2800, "Выставка"),
    (date(2026,3,18), "расход", "Кафе и рестораны",      3500, "Ресторан"),
    (date(2026,3,20), "расход", "Одежда",               12000, "Весенний гардероб"),
    (date(2026,3,22), "доход",  "Фриланс",              45000, "Проект — SEO"),
    (date(2026,3,25), "расход", "Продукты",              6200, "Пятёрочка"),
    (date(2026,3,26), "расход", "Прочее",                1800, "Мелочи"),
    (date(2026,3,28), "расход", "Крупные покупки",      25000, "Электронная книга"),
]


def create_demo(wb):
    ws = wb.create_sheet("Демо")
    ws.tab_color = "FF9800"

    title(ws, 1, "ДЕМО-ДАННЫЕ — пример заполнения шаблона", 8, bg="E65100")
    ws.row_dimensions[1].height = 32

    ws.merge_cells('A2:H2')
    cl = ws['A2']
    cl.value = ("⚠  Этот лист можно удалить после изучения шаблона. "
                "Данные служат для демонстрации работы дашборда и графиков.")
    cl.font = _font(True, "E65100", 10)
    cl.fill = _f(ORG_LT); cl.alignment = _a('left'); cl.border = _b()
    ws.row_dimensions[2].height = 24
    ws.row_dimensions[3].height = 8

    headers = ["Дата", "Тип", "Категория", "Сумма", "Комментарий", "Месяц", "Год", "Мес.№"]
    widths  = [14,     12,    24,           15,      32,            16,       8,     8]
    bg_cols = [H_BG]*5 + [SH_BG]*3

    for i, (h, w, bg) in enumerate(zip(headers, widths, bg_cols), 1):
        hd(ws, 4, i, h, bg=bg)
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[4].height = 26

    for idx, (dt, typ, cat, amt, comment) in enumerate(DEMO_DATA):
        r = 5 + idx
        rb = ODD if idx % 2 == 0 else EVN
        ab = LBG
        from calendar import month_name
        import locale

        # Месяц на русском через словарь
        m_ru = MONTHS_RU[dt.month - 1]

        wc(ws, r, 1, dt, bg=rb, ha='center', fmt=FMT_DATE)
        wc(ws, r, 2, typ, bg=rb, ha='center',
           fg=GRN if typ == "доход" else RED, bold=True)
        wc(ws, r, 3, cat, bg=rb)
        wc(ws, r, 4, amt, bg=rb, ha='right', fmt=FMT_RUBN)
        wc(ws, r, 5, comment, bg=rb)
        wc(ws, r, 6, m_ru, bg=ab, ha='center', italic=True, fg=TXS, sz=9)
        wc(ws, r, 7, dt.year, bg=ab, ha='center', italic=True, fg=TXS, sz=9)
        wc(ws, r, 8, dt.month, bg=ab, ha='center', italic=True, fg=TXS, sz=9)

    ws.auto_filter.ref = 'A4:H4'
    ws.freeze_panes = 'A5'
    return ws


# ═══════════════════════════════════════════════════════════════════════════════
# НАПОЛНИТЬ ЛИСТ ОПЕРАЦИИ ДЕМО-ДАННЫМИ
# ═══════════════════════════════════════════════════════════════════════════════
def fill_operatsii_with_demo(wb):
    ws = wb["Операции"]
    for idx, (dt, typ, cat, amt, comment) in enumerate(DEMO_DATA):
        r = 4 + idx
        m_ru = MONTHS_RU[dt.month - 1]
        ws.cell(row=r, column=1).value = dt
        ws.cell(row=r, column=1).number_format = FMT_DATE
        ws.cell(row=r, column=2).value = typ
        ws.cell(row=r, column=3).value = cat
        ws.cell(row=r, column=4).value = amt
        ws.cell(row=r, column=5).value = comment
        # Месяц, год, мес.№ — уже стоят формулы, но для demo-листа запишем значения
        # Формулы уже есть в ячейках, просто пропускаем


# ═══════════════════════════════════════════════════════════════════════════════
# ГЛАВНАЯ ФУНКЦИЯ
# ═══════════════════════════════════════════════════════════════════════════════
def main():
    wb = Workbook()
    # Удалить дефолтный лист
    default = wb.active
    wb.remove(default)

    # Создать листы в нужном порядке
    create_spravochniki(wb)   # сначала — т.к. на него ссылаются
    create_operatsii(wb)
    create_byudzhet(wb)
    create_aktivy(wb)
    create_diagnostika(wb)
    create_dashboard(wb)
    create_demo(wb)

    # Переставить листы: Дашборд первым
    sheet_order = [
        "Дашборд", "Операции", "Бюджет",
        "Активы и долги", "Финансовая диагностика",
        "Справочники", "Демо"
    ]
    for i, name in enumerate(sheet_order):
        if name in wb.sheetnames:
            idx = wb.sheetnames.index(name)
            ws = wb.worksheets[idx]
            wb.move_sheet(ws, offset=i - idx)

    # Заполнить Операции демо-данными (значения поверх формул для 1-47 строк)
    fill_operatsii_with_demo(wb)

    # Сделать Дашборд активным
    wb.active = wb["Дашборд"]

    fname = "/home/user/personal_finance_dashboard.xlsx"
    wb.save(fname)
    print(f"✅ Файл создан: {fname}")
    print(f"   Листов: {len(wb.sheetnames)}")
    print(f"   Порядок: {', '.join(wb.sheetnames)}")


if __name__ == "__main__":
    main()
