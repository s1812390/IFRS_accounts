#!/usr/bin/env python3
"""
IFRS Full Financial Statement Mapping Generator
Generates 6 Excel mapping files for IFRS reporting SaaS product.
Data sources: TB_BALANCE, TB_TURNOVER, JOURNAL_DETAIL, SUBLEDGER_AR/AP, EXTERNAL_DATA
"""

import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── STYLES ────────────────────────────────────────────────────────────────────

def fill(hex_color):
    return PatternFill(start_color=hex_color, end_color=hex_color, fill_type='solid')

def border():
    s = Side(style='thin', color='BFBFBF')
    return Border(left=s, right=s, top=s, bottom=s)

FILLS = {
    'section_header':    fill('1F3864'),
    'subsection_header': fill('2E75B6'),
    'rollforward_header':fill('375623'),
    'subtotal':          fill('BDD7EE'),
    'total':             fill('1F3864'),
    'line_even':         fill('F9FBFE'),
    'line_odd':          fill('FFFFFF'),
    'coa':               fill('FFF2CC'),
    'ds_tb_balance':     fill('D9EAD3'),
    'ds_tb_turnover':    fill('FCE5CD'),
    'ds_journal':        fill('CFE2F3'),
    'ds_subledger':      fill('EAD1DC'),
    'ds_external':       fill('F4CCCC'),
    'ds_calc':           fill('E8EAED'),
    'note_header':       fill('F3F3F3'),
}

FONTS = {
    'section_header':    Font(name='Calibri', bold=True, color='FFFFFF', size=10),
    'subsection_header': Font(name='Calibri', bold=True, color='FFFFFF', size=10),
    'rollforward_header':Font(name='Calibri', bold=True, color='FFFFFF', size=10),
    'subtotal':          Font(name='Calibri', bold=True, color='1F3864', size=10),
    'total':             Font(name='Calibri', bold=True, color='FFFFFF', size=10),
    'line_item':         Font(name='Calibri', size=10, color='000000'),
    'col_header':        Font(name='Calibri', bold=True, color='FFFFFF', size=10),
    'coa':               Font(name='Calibri', size=10, italic=True, color='7F6000'),
    'note_header':       Font(name='Calibri', bold=True, color='1F3864', size=10),
}

BRD = border()

# ── COLUMN DEFINITIONS ────────────────────────────────────────────────────────

COLS = [
    ('IFRS Code\nКод МСФО',                14),
    ('Line Item (EN)\nНаименование (EN)',   46),
    ('Наименование (RU)',                   46),
    ('Row Type\nТип строки',               16),
    ('Mapping Type\nТип маппинга',         18),
    ('Data Source\nИсточник данных',        16),
    ('Section (EN)\nРаздел (EN)',          22),
    ('Раздел (RU)',                         22),
    ('IFRS Reference\nСтандарт / параграф', 20),
    ('Notes Ref\nПримечание №',            13),
    ('Sign\nЗнак',                          7),
    ('COA Account Code\nКод счёта (маппинг)',22),
    ('Formula Logic\nФормула',              32),
    ('Comments (EN)',                       34),
    ('Комментарии (RU)',                    34),
]

DS_COLOR = {
    'TB_BALANCE':     'ds_tb_balance',
    'TB_TURNOVER':    'ds_tb_turnover',
    'JOURNAL_DETAIL': 'ds_journal',
    'SUBLEDGER_AR':   'ds_subledger',
    'SUBLEDGER_AP':   'ds_subledger',
    'EXTERNAL_DATA':  'ds_external',
    'CALCULATED':     'ds_calc',
    'CROSS_REF':      'ds_calc',
    'N/A':            'ds_calc',
}

# ── HELPERS ──────────────────────────────────────────────────────────────────

def set_col_widths(ws):
    for i, (_, w) in enumerate(COLS, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

def write_col_header(ws):
    ws.row_dimensions[1].height = 36
    for i, (hdr, _) in enumerate(COLS, 1):
        c = ws.cell(row=1, column=i, value=hdr)
        c.fill = FILLS['section_header']
        c.font = FONTS['col_header']
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = BRD
    # COA column header → gold
    coa = ws.cell(row=1, column=12)
    coa.fill = fill('BF8F00')
    coa.font = Font(name='Calibri', bold=True, color='FFFFFF', size=10)
    coa.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f'A1:{get_column_letter(len(COLS))}1'

def write_row(ws, row_num, data, even=True):
    """
    data: (code, en, ru, row_type, map_type, data_src,
           sect_en, sect_ru, ifrs_ref, notes_ref, sign,
           formula, comm_en, comm_ru)
    """
    if len(data) == 15:
        (code, en, ru, rtype, mtype, dsrc,
         s_en, s_ru, ref, nref, sign, _coa_ph, formula, c_en, c_ru) = data
    else:
        (code, en, ru, rtype, mtype, dsrc,
         s_en, s_ru, ref, nref, sign, formula, c_en, c_ru) = data

    vals = [code, en, ru, rtype, mtype, dsrc,
            s_en, s_ru, ref, nref, sign,
            '',   formula, c_en, c_ru]

    if rtype == 'section_header':
        fk, fnt, h = 'section_header',    FONTS['section_header'],    20
    elif rtype == 'subsection_header':
        fk, fnt, h = 'subsection_header', FONTS['subsection_header'], 18
    elif rtype == 'rollforward_header':
        fk, fnt, h = 'rollforward_header',FONTS['rollforward_header'],18
    elif rtype == 'subtotal':
        fk, fnt, h = 'subtotal',          FONTS['subtotal'],          16
    elif rtype == 'total':
        fk, fnt, h = 'total',             FONTS['total'],             18
    else:
        fk = 'line_even' if even else 'line_odd'
        fnt, h = FONTS['line_item'], 15

    ws.row_dimensions[row_num].height = h

    for i, v in enumerate(vals, 1):
        c = ws.cell(row=row_num, column=i, value=v)
        c.fill = FILLS[fk]
        c.font = fnt
        c.border = BRD

        if i == 1:
            c.alignment = Alignment(horizontal='center', vertical='center')
        elif i in (2, 3) and rtype == 'line_item':
            c.alignment = Alignment(horizontal='left', vertical='center', indent=1, wrap_text=True)
        elif i in (2, 3) and rtype in ('rollforward_open','rollforward_move','rollforward_close','disaggregation','narrative'):
            c.alignment = Alignment(horizontal='left', vertical='center', indent=2, wrap_text=True)
        else:
            c.alignment = Alignment(horizontal='left', vertical='center', wrap_text=(i in (2,3,13,14,15)))

        # Data Source column → color-coded
        if i == 6 and dsrc in DS_COLOR:
            c.fill = FILLS[DS_COLOR.get(dsrc, 'ds_calc')]
            c.font = Font(name='Calibri', size=9, bold=True, color='000000')
            c.alignment = Alignment(horizontal='center', vertical='center')

        # COA column → yellow input cell
        if i == 12:
            can_map = mtype in ('account_mapping','rollforward_open','rollforward_move',
                                'rollforward_close','disaggregation')
            if can_map and rtype not in ('section_header','subsection_header',
                                         'rollforward_header','subtotal','total'):
                c.fill = FILLS['coa']
                c.font = FONTS['coa']
                c.alignment = Alignment(horizontal='center', vertical='center')
                c.value = ''
            else:
                c.value = ''

def make_sheet(wb, title, rows):
    ws = wb.create_sheet(title=title)
    set_col_widths(ws)
    write_col_header(ws)
    even = True
    for i, row in enumerate(rows, 2):
        write_row(ws, i, row, even)
        if row[3] == 'line_item':
            even = not even
    return ws

# ─────────────────────────────────────────────────────────────────────────────
# DATA — helper shorthand: H=section_header, SH=subsection_header,
#         LI=line_item, ST=subtotal, TO=total, RH=rollforward_header,
#         RO=rollforward_open, RM=rollforward_move, RC=rollforward_close,
#         DIS=disaggregation, NAR=narrative
# ─────────────────────────────────────────────────────────────────────────────

H  = 'section_header'
SH = 'subsection_header'
LI = 'line_item'
ST = 'subtotal'
TO = 'total'
RH = 'rollforward_header'
RO = 'rollforward_open'
RM = 'rollforward_move'
RC = 'rollforward_close'
DI = 'disaggregation'
NA = 'narrative'

AM = 'account_mapping'
CS = 'cross_statement'
CA = 'calculated'
NA_SRC = 'N/A'

TB  = 'TB_BALANCE'
TBT = 'TB_TURNOVER'
JD  = 'JOURNAL_DETAIL'
SAR = 'SUBLEDGER_AR'
SAP = 'SUBLEDGER_AP'
EXT = 'EXTERNAL_DATA'
CALC= 'CALCULATED'
XRF = 'CROSS_REF'


# ══════════════════════════════════════════════════════════════════════════════
# 01  BALANCE SHEET  (BS)
# ══════════════════════════════════════════════════════════════════════════════
# tuple: (code, en, ru, row_type, map_type, data_src, sect_en, sect_ru,
#         ifrs_ref, notes_ref, sign, formula, comm_en, comm_ru)

BS_ROWS = [
    # ── ASSETS ──────────────────────────────────────────────────────────────
    ('',      'ASSETS', 'АКТИВЫ', H, NA_SRC, NA_SRC, 'Assets','Активы','IAS 1.54','','','','',''),

    # Current Assets
    ('',      'CURRENT ASSETS','ТЕКУЩИЕ АКТИВЫ', SH, NA_SRC, NA_SRC,
     'Current Assets','Текущие активы','IAS 1.54','','','','',''),

    ('BS10100','Cash and cash equivalents','Денежные средства и их эквиваленты',
     LI, AM, TB, 'Current Assets','Текущие активы','IAS 1.54(i); IAS 7.6','Note 20','+','',
     'Cash on hand, bank current accounts, short-term deposits <3 months',
     'Касса, расчётные счета, депозиты до 3 мес.'),

    ('BS10200','Trade receivables','Торговая дебиторская задолженность',
     LI, AM, TB, 'Current Assets','Текущие активы','IAS 1.54(h); IFRS 9.5','Note 8','+','',
     'Net of ECL allowance. See NOTE_RECV for breakdown.',
     'За вычетом резерва ОКУ. См. раскрытие дебиторки.'),

    ('BS10300','Other receivables','Прочая дебиторская задолженность',
     LI, AM, TB, 'Current Assets','Текущие активы','IAS 1.54(h)','Note 8','+','',
     'VAT receivable, employee receivables, other',
     'НДС к возмещению, задолженность сотрудников, прочее'),

    ('BS10400','Prepayments and contract assets','Авансы выданные и активы по договорам',
     LI, AM, TB, 'Current Assets','Текущие активы','IAS 1.54; IFRS 15.105','Note 3; Note 9','+','',
     'Prepaid expenses and IFRS 15 contract assets (current)',
     'Авансы выданные и активы по договорам МСФО 15 (краткоср.)'),

    ('BS10500','Inventories','Запасы',
     LI, AM, TB, 'Current Assets','Текущие активы','IAS 1.54(g); IAS 2','Note 10','+','',
     'At lower of cost and NRV. See NOTE_INVENT for breakdown.',
     'По меньшей из: себестоимость и ЧРС. См. раскрытие запасов.'),

    ('BS10600','Current income tax asset','Текущий налоговый актив',
     LI, AM, TB, 'Current Assets','Текущие активы','IAS 1.54(n); IAS 12','Note 18','+','',
     'Overpayment of income tax','Переплата по налогу на прибыль'),

    ('BS10700','Other financial assets (current)','Прочие финансовые активы (краткоср.)',
     LI, AM, TB, 'Current Assets','Текущие активы','IAS 1.54(d); IFRS 9','Note 14','+','',
     'Short-term deposits >3m, loans receivable current, derivative assets',
     'Депозиты >3 мес., займы выданные краткоср., производные активы'),

    ('BS10800','Assets classified as held for sale','Активы, предназначенные для продажи',
     LI, AM, TB, 'Current Assets','Текущие активы','IAS 1.54(j); IFRS 5','Note 21','+','',
     'Non-current assets/disposal groups held for sale (IFRS 5)',
     'Внеоборотные активы/группы выбытия, классифицированные как УПДП'),

    ('BS10900','Other current assets','Прочие текущие активы',
     LI, AM, TB, 'Current Assets','Текущие активы','IAS 1.54','','+','',
     'Residual current assets not classified above',
     'Прочие текущие активы, не классифицированные выше'),

    ('BS11000','TOTAL CURRENT ASSETS','ИТОГО ТЕКУЩИЕ АКТИВЫ',
     ST, CA, CALC, 'Current Assets','Текущие активы','IAS 1.54','',' +','',
     'BS10100+BS10200+BS10300+BS10400+BS10500+BS10600+BS10700+BS10800+BS10900','',''),

    # Non-Current Assets
    ('',      'NON-CURRENT ASSETS','ДОЛГОСРОЧНЫЕ АКТИВЫ', SH, NA_SRC, NA_SRC,
     'Non-Current Assets','Долгосрочные активы','IAS 1.54','','','','',''),

    ('BS20100','Property, plant and equipment','Основные средства',
     LI, AM, TB, 'Non-Current Assets','Долгосрочные активы','IAS 1.54(a); IAS 16','Note 5','+','',
     'Net carrying amount (gross cost less accumulated depreciation & impairment)',
     'Остаточная стоимость (первонач. стоимость за вычетом амортизации и обесценения)'),

    ('BS20200','Right-of-use assets','Активы в форме права пользования (МСФО 16)',
     LI, AM, TB, 'Non-Current Assets','Долгосрочные активы','IAS 1.54(a); IFRS 16','Note 6','+','',
     'Net carrying amount of ROU assets. See NOTE_LEASES.',
     'Остаточная стоимость ППА. См. раскрытие аренды.'),

    ('BS20300','Investment property','Инвестиционная недвижимость',
     LI, AM, TB, 'Non-Current Assets','Долгосрочные активы','IAS 1.54(b); IAS 40','Note 7','+','',
     'Fair value or cost model. See NOTE_IP rollforward.',
     'По справедливой стоимости или по стоимости. См. раскрытие.'),

    ('BS20400','Goodwill','Деловая репутация (гудвил)',
     LI, AM, TB, 'Non-Current Assets','Долгосрочные активы','IAS 1.54(c); IFRS 3; IAS 36','Note 4','+','',
     'Subject to annual impairment test (IAS 36). No amortisation.',
     'Ежегодный тест на обесценение (МСФО 36). Не амортизируется.'),

    ('BS20500','Other intangible assets','Прочие нематериальные активы',
     LI, AM, TB, 'Non-Current Assets','Долгосрочные активы','IAS 1.54(c); IAS 38','Note 4','+','',
     'Patents, trademarks, software, customer relationships etc.',
     'Патенты, торговые марки, ПО, отношения с клиентами и др.'),

    ('BS20600','Investments in associates','Инвестиции в ассоциированные компании',
     LI, AM, TB, 'Non-Current Assets','Долгосрочные активы','IAS 1.54(e); IAS 28','Note 11','+','',
     'Equity method. Significant influence (20-50%).',
     'Метод долевого участия. Значительное влияние (20-50%).'),

    ('BS20700','Investments in joint ventures','Инвестиции в совместные предприятия',
     LI, AM, TB, 'Non-Current Assets','Долгосрочные активы','IAS 1.54(e); IFRS 11','Note 12','+','',
     'Equity method for joint ventures (IFRS 11).',
     'Метод долевого участия для СП (МСФО 11).'),

    ('BS20800','Equity investments at FVOCI','Долевые инвестиции по ССПСД',
     LI, AM, TB, 'Non-Current Assets','Долгосрочные активы','IAS 1.54(d); IFRS 9.4.1.4','Note 14','+','',
     'Equity instruments designated at FVOCI (irrevocable election).',
     'Долевые инструменты, по выбору учитываемые по ССПСД.'),

    ('BS20900','Deferred tax assets','Отложенные налоговые активы',
     LI, AM, TB, 'Non-Current Assets','Долгосрочные активы','IAS 1.54(o); IAS 12','Note 18','+','',
     'Deductible temporary differences, unused tax losses/credits.',
     'Вычитаемые временные разницы, неприм. налог. убытки/вычеты.'),

    ('BS21000','Other financial assets (non-current)','Прочие финансовые активы (долгосрочные)',
     LI, AM, TB, 'Non-Current Assets','Долгосрочные активы','IAS 1.54(d); IFRS 9','Note 14','+','',
     'Long-term deposits, loans receivable NC, debt FVOCI/amortised cost',
     'Долгоср. депозиты, займы выданные долгоср., долговые инвестиции'),

    ('BS21100','Other non-current assets','Прочие долгосрочные активы',
     LI, AM, TB, 'Non-Current Assets','Долгосрочные активы','IAS 1.54','','+','',
     'Long-term prepayments, contract assets (NC), other',
     'Долгоср. авансы, активы по договорам (долгоср.), прочее'),

    ('BS21200','TOTAL NON-CURRENT ASSETS','ИТОГО ДОЛГОСРОЧНЫЕ АКТИВЫ',
     ST, CA, CALC, 'Non-Current Assets','Долгосрочные активы','IAS 1.54','','+','',
     'BS20100+BS20200+BS20300+BS20400+BS20500+BS20600+BS20700+BS20800+BS20900+BS21000+BS21100','',''),

    ('BS30000','TOTAL ASSETS','ИТОГО АКТИВЫ',
     TO, CA, CALC, 'Total','Итого','IAS 1.54','','+','',
     'BS11000 + BS21200','Must equal Total Equity and Liabilities',
     'Должно равняться итого капитал и обязательства'),

    # ── EQUITY ───────────────────────────────────────────────────────────────
    ('',      'EQUITY AND LIABILITIES','КАПИТАЛ И ОБЯЗАТЕЛЬСТВА', H, NA_SRC, NA_SRC,
     'Equity & Liabilities','Капитал и обязательства','IAS 1.54','','','','',''),

    ('',      'EQUITY','КАПИТАЛ', SH, NA_SRC, NA_SRC,
     'Equity','Капитал','IAS 1.54(r)','','','','',''),

    ('BS40100','Share capital','Акционерный (уставный) капитал',
     LI, AM, TB, 'Equity','Капитал','IAS 1.54(r); IAS 1.79(a)(i)','Note 22','+','',
     'Authorised and issued share capital at par value',
     'Разрешённый и выпущенный акционерный капитал по номинальной стоимости'),

    ('BS40200','Share premium','Эмиссионный доход',
     LI, AM, TB, 'Equity','Капитал','IAS 1.54(r); IAS 1.79(a)(ii)','Note 22','+','',
     'Excess of issue price over par value','Превышение цены выпуска над номинальной стоимостью'),

    ('BS40300','Treasury shares','Собственные выкупленные акции',
     LI, AM, TB, 'Equity','Капитал','IAS 1.54(r); IAS 32.33','Note 22','-','',
     'Cost of own shares repurchased (deducted from equity)',
     'Стоимость выкупленных собственных акций (вычитается из капитала)'),

    ('BS40400','Retained earnings / (Accumulated deficit)','Нераспределённая прибыль / (накопленный убыток)',
     LI, AM, TB, 'Equity','Капитал','IAS 1.54(r)','Note 23','+','',
     'Cumulative profit/loss retained in the business',
     'Накопленная прибыль/(убыток), оставшаяся в компании'),

    ('BS40500','Revaluation reserve','Резерв переоценки',
     LI, AM, TB, 'Equity','Капитал','IAS 1.54(r); IAS 16.39; IAS 38.85','Note 22','+/-','',
     'PP&E / intangible revaluation surplus (OCI items not reclassified)',
     'Прирост стоимости от переоценки ОС/НМА (статьи ПСД без переклассификации)'),

    ('BS40600','Foreign currency translation reserve','Резерв курсовых разниц при пересчёте',
     LI, AM, TB, 'Equity','Капитал','IAS 1.54(r); IAS 21.52(b)','Note 22','+/-','',
     'Cumulative FX differences on translation of foreign operations',
     'Накопленные курсовые разницы при пересчёте иностранных подразделений'),

    ('BS40700','Cash flow hedge reserve','Резерв хеджирования денежных потоков',
     LI, AM, TB, 'Equity','Капитал','IAS 1.54(r); IFRS 9.6.5.11','Note 22','+/-','',
     'Effective portion of gains/losses on cash flow hedging instruments',
     'Эффективная часть прибылей/убытков по инструментам хеджирования ДП'),

    ('BS40800','FVOCI equity reserve','Резерв по долевым инструментам ССПСД',
     LI, AM, TB, 'Equity','Капитал','IAS 1.54(r); IFRS 9.4.1.4','Note 22','+/-','',
     'Cumulative fair value changes of equity instruments designated FVOCI',
     'Накопленные изменения справедливой стоимости долевых инструментов ССПСД'),

    ('BS40900','Other reserves','Прочие резервы',
     LI, AM, TB, 'Equity','Капитал','IAS 1.54(r)','Note 22','+/-','',
     'Legal reserve, dividend equalisation, share-based payment reserve, etc.',
     'Законодательный резерв, резерв по акционерным вознаграждениям и др.'),

    ('BS41000','Equity attributable to owners of the parent','Капитал, относимый к акционерам материнской компании',
     ST, CA, CALC, 'Equity','Капитал','IAS 1.54(r)','','+','',
     'BS40100+BS40200+BS40300+BS40400+BS40500+BS40600+BS40700+BS40800+BS40900','',''),

    ('BS41100','Non-controlling interests','Неконтролирующие доли участия',
     LI, AM, TB, 'Equity','Капитал','IAS 1.54(q); IFRS 10','Note 24','+','',
     'Equity in subsidiaries not attributable to parent. Presented within equity.',
     'Доля в дочерних компаниях, не принадлежащая материнской. Часть капитала.'),

    ('BS41200','TOTAL EQUITY','ИТОГО КАПИТАЛ',
     ST, CA, CALC, 'Equity','Капитал','IAS 1.54','','+','',
     'BS41000 + BS41100','',''),

    # Non-Current Liabilities
    ('',      'NON-CURRENT LIABILITIES','ДОЛГОСРОЧНЫЕ ОБЯЗАТЕЛЬСТВА', SH, NA_SRC, NA_SRC,
     'Non-Current Liabilities','Долгосрочные обязательства','IAS 1.54','','','','',''),

    ('BS50100','Borrowings (non-current)','Заёмные средства (долгосрочные)',
     LI, AM, TB, 'Non-Current Liabilities','Долгосрочные обязательства','IAS 1.54(m); IFRS 9','Note 16','-','',
     'Bank loans, bonds, notes payable due >12 months. At amortised cost.',
     'Банковские кредиты, облигации, векселя со сроком >12 мес. По амортизируемой стоимости.'),

    ('BS50200','Lease liabilities (non-current)','Обязательства по аренде (долгосрочные)',
     LI, AM, TB, 'Non-Current Liabilities','Долгосрочные обязательства','IAS 1.54(m); IFRS 16','Note 6','-','',
     'Non-current portion of IFRS 16 lease liabilities. See NOTE_LEASES.',
     'Долгосрочная часть обязательств по аренде МСФО 16. См. раскрытие.'),

    ('BS50300','Deferred tax liabilities','Отложенные налоговые обязательства',
     LI, AM, TB, 'Non-Current Liabilities','Долгосрочные обязательства','IAS 1.54(o); IAS 12','Note 18','-','',
     'Taxable temporary differences. See NOTE_TAX for movement.',
     'Налогооблагаемые временные разницы. Движение - в примечании.'),

    ('BS50400','Retirement benefit obligations','Обязательства по пенсионным планам',
     LI, AM, TB, 'Non-Current Liabilities','Долгосрочные обязательства','IAS 1.54(l); IAS 19','Note 19','-','',
     'Defined benefit pension obligations net of plan assets. See NOTE_EMP.',
     'Обязательства по пенсионным планам с уст. выплатами за вычетом активов. Cм. примечание.'),

    ('BS50500','Provisions (non-current)','Резервы (долгосрочные)',
     LI, AM, TB, 'Non-Current Liabilities','Долгосрочные обязательства','IAS 1.54(l); IAS 37','Note 17','-','',
     'Restructuring, environmental, warranty provisions due >12 months.',
     'Резервы под реструктуризацию, экологию, гарантии со сроком >12 мес.'),

    ('BS50600','Other financial liabilities (non-current)','Прочие финансовые обязательства (долгосрочные)',
     LI, AM, TB, 'Non-Current Liabilities','Долгосрочные обязательства','IAS 1.54(m); IFRS 9','Note 15','-','',
     'Derivative liabilities, contingent consideration, other financial NC',
     'Производные обязательства, условное возмещение, прочие финанс. NC'),

    ('BS50700','Other non-current liabilities','Прочие долгосрочные обязательства',
     LI, AM, TB, 'Non-Current Liabilities','Долгосрочные обязательства','IAS 1.54','','','-','','',''),

    ('BS50800','TOTAL NON-CURRENT LIABILITIES','ИТОГО ДОЛГОСРОЧНЫЕ ОБЯЗАТЕЛЬСТВА',
     ST, CA, CALC, 'Non-Current Liabilities','Долгосрочные обязательства','IAS 1.54','','-','',
     'BS50100+BS50200+BS50300+BS50400+BS50500+BS50600+BS50700','',''),

    # Current Liabilities
    ('',      'CURRENT LIABILITIES','ТЕКУЩИЕ ОБЯЗАТЕЛЬСТВА', SH, NA_SRC, NA_SRC,
     'Current Liabilities','Текущие обязательства','IAS 1.54','','','','',''),

    ('BS60100','Trade payables','Торговая кредиторская задолженность',
     LI, AM, TB, 'Current Liabilities','Текущие обязательства','IAS 1.54(k); IFRS 9','Note 13','-','',
     'Amounts owed to suppliers for goods/services received.',
     'Задолженность перед поставщиками за полученные товары/услуги.'),

    ('BS60200','Other payables','Прочая кредиторская задолженность',
     LI, AM, TB, 'Current Liabilities','Текущие обязательства','IAS 1.54(k)','Note 13','-','',
     'VAT payable, payroll taxes, other non-trade payables.',
     'НДС к уплате, налоги с зарплаты, прочая неторговая задолженность.'),

    ('BS60300','Accrued liabilities','Начисленные обязательства',
     LI, AM, TB, 'Current Liabilities','Текущие обязательства','IAS 1.54(k)','Note 13','-','',
     'Accrued bonuses, accrued interest, other accruals.',
     'Начисленные бонусы, начисленные проценты, прочие начисления.'),

    ('BS60400','Current income tax liabilities','Текущие обязательства по налогу на прибыль',
     LI, AM, TB, 'Current Liabilities','Текущие обязательства','IAS 1.54(n); IAS 12','Note 18','-','',
     'Income tax payable for current and prior periods.',
     'Налог на прибыль к уплате за текущий и предыдущие периоды.'),

    ('BS60500','Borrowings (current)','Заёмные средства (краткосрочные)',
     LI, AM, TB, 'Current Liabilities','Текущие обязательства','IAS 1.54(m); IFRS 9','Note 16','-','',
     'Short-term loans, current portion of long-term borrowings.',
     'Краткосрочные кредиты, текущая часть долгосрочных займов.'),

    ('BS60600','Lease liabilities (current)','Обязательства по аренде (краткосрочные)',
     LI, AM, TB, 'Current Liabilities','Текущие обязательства','IAS 1.54(m); IFRS 16','Note 6','-','',
     'Current portion of IFRS 16 lease liabilities (next 12 months).',
     'Текущая часть обязательств по аренде МСФО 16 (ближайшие 12 мес.).'),

    ('BS60700','Provisions (current)','Резервы (краткосрочные)',
     LI, AM, TB, 'Current Liabilities','Текущие обязательства','IAS 1.54(l); IAS 37','Note 17','-','',
     'Warranty, legal claims, restructuring provisions due ≤12 months.',
     'Гарантийные, судебные, реструктуризационные резервы ≤12 мес.'),

    ('BS60800','Contract liabilities','Обязательства по договорам с покупателями',
     LI, AM, TB, 'Current Liabilities','Текущие обязательства','IAS 1.54(k); IFRS 15.105','Note 3','-','',
     'IFRS 15: advances from customers, deferred revenue (current).',
     'МСФО 15: авансы от покупателей, отложенная выручка (краткоср.).'),

    ('BS60900','Liabilities associated with assets held for sale','Обязательства, связанные с активами для продажи',
     LI, AM, TB, 'Current Liabilities','Текущие обязательства','IAS 1.54(p); IFRS 5','Note 21','-','',
     'Liabilities of disposal groups classified as held for sale.',
     'Обязательства групп выбытия, классифицированных как УПДП.'),

    ('BS61000','Other financial liabilities (current)','Прочие финансовые обязательства (краткосрочные)',
     LI, AM, TB, 'Current Liabilities','Текущие обязательства','IAS 1.54(m); IFRS 9','Note 15','-','',
     'Derivative liabilities (current), dividends payable.',
     'Производные обязательства (краткоср.), дивиденды к выплате.'),

    ('BS61100','Other current liabilities','Прочие текущие обязательства',
     LI, AM, TB, 'Current Liabilities','Текущие обязательства','IAS 1.54','','','-','','',''),

    ('BS61200','TOTAL CURRENT LIABILITIES','ИТОГО ТЕКУЩИЕ ОБЯЗАТЕЛЬСТВА',
     ST, CA, CALC, 'Current Liabilities','Текущие обязательства','IAS 1.54','','-','',
     'BS60100+...+BS61100','',''),

    ('BS70000','TOTAL LIABILITIES','ИТОГО ОБЯЗАТЕЛЬСТВА',
     ST, CA, CALC, 'Total','Итого','IAS 1.54','','-','',
     'BS50800 + BS61200','',''),

    ('BS80000','TOTAL EQUITY AND LIABILITIES','ИТОГО КАПИТАЛ И ОБЯЗАТЕЛЬСТВА',
     TO, CA, CALC, 'Total','Итого','IAS 1.54','','','',
     'BS41200 + BS70000  →  MUST EQUAL BS30000',
     'Balancing check: = Total Assets','Проверка баланса: = Итого активы'),
]


# ══════════════════════════════════════════════════════════════════════════════
# 02  INCOME STATEMENT  (IS) + OCI + EPS
# ══════════════════════════════════════════════════════════════════════════════

IS_ROWS = [
    # ── REVENUE ──────────────────────────────────────────────────────────────
    ('',       'REVENUE','ВЫРУЧКА', H, NA_SRC, NA_SRC, 'Revenue','Выручка','IAS 1.82(a)','','','','',''),

    ('IS10100','Revenue from contracts with customers','Выручка по договорам с покупателями',
     LI, AM, TBT, 'Revenue','Выручка','IFRS 15.113; IAS 1.82(a)','Note 3','+','',
     'IFRS 15 revenue: disaggregated in NOTE_REVENUE',
     'Выручка по МСФО 15: разбивка в примечании NOTE_REVENUE'),

    ('IS10200','Other operating income','Прочие операционные доходы',
     LI, AM, TBT, 'Revenue','Выручка','IAS 1.82; IAS 1.97','Note 3','+','',
     'Government grants, gains on asset disposal, other income',
     'Гос. гранты, прибыль от выбытия активов, прочие доходы'),

    ('IS10300','TOTAL REVENUE','ИТОГО ВЫРУЧКА',
     ST, CA, CALC, 'Revenue','Выручка','IAS 1.82','','+','',
     'IS10100 + IS10200','',''),

    # ── COST OF SALES ─────────────────────────────────────────────────────────
    ('IS20100','Cost of goods sold / Cost of sales','Себестоимость продаж',
     LI, AM, TBT, 'Cost of Sales','Себестоимость','IAS 1.99; IAS 2','Note 25','-','',
     'Direct costs: materials, labour, production overhead. See expenses note.',
     'Прямые затраты: материалы, труд, производственные накладные.'),

    ('IS20200','GROSS PROFIT','ВАЛОВАЯ ПРИБЫЛЬ',
     ST, CA, CALC, 'Gross Profit','Валовая прибыль','IAS 1.82A','','+','',
     'IS10300 - IS20100','',''),

    # ── OPERATING EXPENSES ────────────────────────────────────────────────────
    ('',       'OPERATING EXPENSES','ОПЕРАЦИОННЫЕ РАСХОДЫ', SH, NA_SRC, NA_SRC,
     'Operating Expenses','Операционные расходы','IAS 1.99','','','','',''),

    ('IS30100','Distribution and selling expenses','Коммерческие расходы',
     LI, AM, TBT, 'Operating Expenses','Операционные расходы','IAS 1.99','Note 26','-','',
     'Marketing, sales force, distribution, advertising costs',
     'Маркетинг, продажи, дистрибуция, реклама'),

    ('IS30200','Administrative expenses','Административные расходы',
     LI, AM, TBT, 'Operating Expenses','Операционные расходы','IAS 1.99','Note 27','-','',
     'Management, HR, legal, finance function, office costs',
     'Управление, HR, юридические, финансовые функции, офис'),

    ('IS30300','Research and development expenses','Расходы на исследования и разработки',
     LI, AM, TBT, 'Operating Expenses','Операционные расходы','IAS 38.126','Note 28','-','',
     'R&D costs expensed. Development costs may be capitalised per IAS 38.',
     'Затраты на НИОКР в расходах. Разработка может капитализироваться по МСФО 38.'),

    ('IS30400','Impairment losses on financial assets (ECL)','Убытки от обесценения финансовых активов (ОКУ)',
     LI, AM, TBT, 'Operating Expenses','Операционные расходы','IFRS 9.5.5; IAS 1.82(ba)','Note 8; Note 14','-','',
     'Expected credit loss charge for trade receivables and other fin. assets',
     'Начисление ожидаемых кредитных убытков по дебиторке и фин. активам'),

    ('IS30500','Other operating expenses','Прочие операционные расходы',
     LI, AM, TBT, 'Operating Expenses','Операционные расходы','IAS 1.82','','-','',
     'Losses on disposal, write-offs, other non-recurring operational items',
     'Убытки от выбытия, списания, прочие нерегулярные операционные статьи'),

    ('IS40000','OPERATING PROFIT / (LOSS)','ОПЕРАЦИОННАЯ ПРИБЫЛЬ / (УБЫТОК)',
     ST, CA, CALC, 'Operating Profit','Операционная прибыль','IAS 1.82','','+','',
     'IS20200 - IS30100 - IS30200 - IS30300 - IS30400 - IS30500',
     'EBIT (Earnings Before Interest and Tax)','EBIT (прибыль до процентов и налогов)'),

    # ── FINANCE ───────────────────────────────────────────────────────────────
    ('',       'FINANCE INCOME AND COSTS','ФИНАНСОВЫЕ ДОХОДЫ И РАСХОДЫ', SH, NA_SRC, NA_SRC,
     'Finance','Финансы','IAS 1.82(a)(b)','','','','',''),

    ('IS50100','Finance income','Финансовые доходы',
     LI, AM, TBT, 'Finance','Финансы','IAS 1.82(a)','Note 29','+','',
     'Interest income on deposits, loans. Dividend income from investments.',
     'Процентный доход по депозитам, займам. Дивидендный доход.'),

    ('IS50200','Finance costs','Финансовые расходы',
     LI, AM, TBT, 'Finance','Финансы','IAS 1.82(b); IAS 23','Note 29','-','',
     'Interest on borrowings (effective interest method), IFRS 16 lease interest.',
     'Проценты по займам (метод эффективной ставки), аренда МСФО 16.'),

    ('IS50300','Share of profit/(loss) of associates','Доля прибыли/(убытка) ассоциированных компаний',
     LI, CS, TBT, 'Finance','Финансы','IAS 1.82(c); IAS 28','Note 11','+/-','',
     'Equity method share of associate post-tax profit/(loss)',
     'Доля в прибыли/(убытке) ассоциированных компаний после налогов'),

    ('IS50400','Share of profit/(loss) of joint ventures','Доля прибыли/(убытка) совместных предприятий',
     LI, CS, TBT, 'Finance','Финансы','IAS 1.82(c); IFRS 11','Note 12','+/-','',
     'Equity method share of JV post-tax profit/(loss)',
     'Доля в прибыли/(убытке) СП после налогов'),

    ('IS60000','PROFIT/(LOSS) BEFORE TAX','ПРИБЫЛЬ/(УБЫТОК) ДО НАЛОГООБЛОЖЕНИЯ',
     ST, CA, CALC, 'PBT','ПДН','IAS 1.82','','+','',
     'IS40000 + IS50100 - IS50200 + IS50300 + IS50400','PBT / EBT','ПДН'),

    # ── TAX ───────────────────────────────────────────────────────────────────
    ('IS70100','Income tax expense / (benefit)','Расходы/(доходы) по налогу на прибыль',
     LI, AM, TBT, 'Tax','Налоги','IAS 1.82(d); IAS 12','Note 18','-','',
     'Current tax + deferred tax. See NOTE_TAX for breakdown.',
     'Текущий налог + отложенный налог. Разбивка в примечании.'),

    ('IS80000','PROFIT/(LOSS) FROM CONTINUING OPERATIONS','ПРИБЫЛЬ/(УБЫТОК) ОТ ПРОДОЛЖАЮЩЕЙСЯ ДЕЯТЕЛЬНОСТИ',
     ST, CA, CALC, 'Continuing','Продолжающаяся деят.','IAS 1.82','','+','',
     'IS60000 - IS70100','',''),

    ('IS90100','Profit/(loss) from discontinued operations','Прибыль/(убыток) от прекращённой деятельности',
     LI, AM, TBT, 'Discontinued','Прекращённая деят.','IAS 1.82(ea); IFRS 5.33','Note 21','+/-','',
     'Post-tax result of discontinued operations and disposal gain/loss',
     'Результат после налогов по прекращённой деятельности и прибыль/убыток от выбытия'),

    ('IS100000','PROFIT/(LOSS) FOR THE PERIOD','ПРИБЫЛЬ/(УБЫТОК) ЗА ПЕРИОД',
     TO, CA, CALC, 'Total','Итого','IAS 1.81A(a)','','+','',
     'IS80000 + IS90100','',''),

    # Attribution
    ('IS100100','  Attributable to owners of the parent','  Владельцы материнской компании',
     LI, CS, CALC, 'Attribution','Распределение','IAS 1.81B(a)(i)','','+','',
     'IS100000 × parent ownership %  (from consolidation)','',''),

    ('IS100200','  Attributable to non-controlling interests','  Неконтролирующие доли участия',
     LI, CS, CALC, 'Attribution','Распределение','IAS 1.81B(a)(ii)','','+','',
     'IS100000 × NCI % (from consolidation)','',''),

    # ── OCI ───────────────────────────────────────────────────────────────────
    ('',       'OTHER COMPREHENSIVE INCOME (OCI)','ПРОЧИЙ СОВОКУПНЫЙ ДОХОД (ПСД)', H, NA_SRC, NA_SRC,
     'OCI','ПСД','IAS 1.82A','','','','',''),

    ('',       'Items that will NOT be reclassified to profit or loss',
     'Статьи, которые НЕ будут переклассифицированы в прибыль или убыток',
     SH, NA_SRC, NA_SRC, 'OCI Non-reclassifiable','ПСД Не переклассифицируемые','IAS 1.82A(a)','','','','',''),

    ('OCI10100','Revaluation surplus on PP&E','Прирост стоимости от переоценки ОС',
     LI, AM, TBT, 'OCI Non-reclassifiable','ПСД Не переклассифицируемые','IAS 1.82A(a); IAS 16.39','Note 5','+/-','',
     'Gross revaluation gain (net of deferred tax below)',
     'Валовый прирост переоценки (за вычетом отл. налога ниже)'),

    ('OCI10200','Remeasurement of defined benefit obligations','Переоценка обязательств по планам с установл. выплатами',
     LI, AM, TBT, 'OCI Non-reclassifiable','ПСД Не переклассифицируемые','IAS 1.82A(a); IAS 19.120','Note 19','+/-','',
     'Actuarial gains/losses on DBO and return on plan assets',
     'Актуарные прибыли/убытки по ОПВ и доход на активы плана'),

    ('OCI10300','Fair value changes — equity investments (FVOCI)','Изменение СС долевых инвестиций (ССПСД)',
     LI, AM, TBT, 'OCI Non-reclassifiable','ПСД Не переклассифицируемые','IAS 1.82A(a); IFRS 9.4.1.4','Note 14','+/-','',
     'Fair value changes of equity instruments designated FVOCI',
     'Изменения справедливой стоимости долевых инструментов ССПСД'),

    ('OCI10400','Income tax relating to non-reclassifiable items','Налог на прибыль по статьям без переклассификации',
     LI, AM, TBT, 'OCI Non-reclassifiable','ПСД Не переклассифицируемые','IAS 12.61A','Note 18','+/-','',
     'Deferred tax effect on OCI items above','Отложенный налог по статьям ПСД выше'),

    ('OCI10500','Total OCI items not reclassified (net of tax)','Итого ПСД статьи без переклассификации (за вычетом налога)',
     ST, CA, CALC, 'OCI Non-reclassifiable','ПСД Не переклассифицируемые','IAS 1.82A','','+/-','',
     'OCI10100+OCI10200+OCI10300+OCI10400','',''),

    ('',       'Items that MAY be reclassified to profit or loss',
     'Статьи, которые МОГУТ быть переклассифицированы в прибыль или убыток',
     SH, NA_SRC, NA_SRC, 'OCI Reclassifiable','ПСД Переклассифицируемые','IAS 1.82A(a)(ii)','','','','',''),

    ('OCI20100','Foreign currency translation differences','Курсовые разницы при пересчёте иностранных подразделений',
     LI, AM, TBT, 'OCI Reclassifiable','ПСД Переклассифицируемые','IAS 1.82A(a)(ii); IAS 21.52','Note 22','+/-','',
     'FX differences on net investments in foreign operations',
     'Курсовые разницы по чистым инвестициям в иностранные подразделения'),

    ('OCI20200','Effective portion of cash flow hedges','Эффективная часть хеджирования денежных потоков',
     LI, AM, TBT, 'OCI Reclassifiable','ПСД Переклассифицируемые','IAS 1.82A(a)(ii); IFRS 9.6.5','Note 22','+/-','',
     'Effective hedge gains/losses deferred in OCI until hedged item affects P&L',
     'Эффективные прибыли/убытки хеджирования в ПСД до влияния на ОПУ'),

    ('OCI20300','Net investment hedges','Хеджирование чистых инвестиций',
     LI, AM, TBT, 'OCI Reclassifiable','ПСД Переклассифицируемые','IAS 1.82A(a)(ii); IFRS 9.6.5.13','Note 22','+/-','',
     'Effective portion of net investment hedge gains/losses',
     'Эффективная часть прибылей/убытков хеджирования чистых инвестиций'),

    ('OCI20400','Fair value changes — debt investments (FVOCI)','Изменение СС долговых инвестиций (ССПСД)',
     LI, AM, TBT, 'OCI Reclassifiable','ПСД Переклассифицируемые','IAS 1.82A(a)(ii); IFRS 9.4.1.2A','Note 14','+/-','',
     'Fair value changes of debt instruments classified FVOCI',
     'Изменения СС долговых инструментов, классифицированных как ССПСД'),

    ('OCI20500','Share of OCI of associates and JVs','Доля ПСД ассоциированных компаний и СП',
     LI, CS, TBT, 'OCI Reclassifiable','ПСД Переклассифицируемые','IAS 28; IFRS 11','Note 11; Note 12','+/-','',
     'Proportionate share of OCI recognised by associates/JVs',
     'Пропорциональная доля ПСД, признанного ассоц. компаниями/СП'),

    ('OCI20600','Income tax relating to reclassifiable items','Налог на прибыль по переклассифицируемым статьям',
     LI, AM, TBT, 'OCI Reclassifiable','ПСД Переклассифицируемые','IAS 12.61A','Note 18','+/-','',
     'Deferred tax effect on reclassifiable OCI items',
     'Отложенный налог по переклассифицируемым статьям ПСД'),

    ('OCI20700','Total OCI items that may be reclassified (net of tax)','Итого переклассифицируемые статьи ПСД (за вычетом налога)',
     ST, CA, CALC, 'OCI Reclassifiable','ПСД Переклассифицируемые','IAS 1.82A','','+/-','',
     'OCI20100+OCI20200+OCI20300+OCI20400+OCI20500+OCI20600','',''),

    ('OCI30000','OTHER COMPREHENSIVE INCOME/(LOSS) FOR THE PERIOD','ПРОЧИЙ СОВОКУПНЫЙ ДОХОД/(УБЫТОК) ЗА ПЕРИОД',
     ST, CA, CALC, 'OCI Total','Итого ПСД','IAS 1.81A(b)','','+/-','',
     'OCI10500 + OCI20700','',''),

    ('OCI40000','TOTAL COMPREHENSIVE INCOME FOR THE PERIOD','ИТОГО СОВОКУПНЫЙ ДОХОД ЗА ПЕРИОД',
     TO, CA, CALC, 'Total','Итого','IAS 1.81A','','+','',
     'IS100000 + OCI30000','',''),

    ('TCI10100','  Attributable to owners of the parent','  Владельцы материнской компании',
     LI, CS, CALC, 'TCI Attribution','Распределение ССД','IAS 1.81B(b)(i)','','+','','','',''),

    ('TCI10200','  Attributable to non-controlling interests','  Неконтролирующие доли участия',
     LI, CS, CALC, 'TCI Attribution','Распределение ССД','IAS 1.81B(b)(ii)','','+','','','',''),

    # ── EPS ───────────────────────────────────────────────────────────────────
    ('',       'EARNINGS PER SHARE','ПРИБЫЛЬ НА АКЦИЮ', SH, NA_SRC, NA_SRC,
     'EPS','Прибыль на акцию','IAS 33','','','','',''),

    ('EPS10100','Basic EPS — continuing operations','Базовая ПНА — продолжающаяся деятельность',
     LI, CA, CALC, 'EPS','Прибыль на акцию','IAS 33.66(a)','Note 30','','',
     'IS80000 attr. to owners / weighted avg. ordinary shares',
     'IS80000 относимая к акционерам / средневзвеш. кол-во акций'),

    ('EPS10200','Diluted EPS — continuing operations','Разводнённая ПНА — продолжающаяся деятельность',
     LI, CA, CALC, 'EPS','Прибыль на акцию','IAS 33.66(b)','Note 30','','',
     'IS80000 attr. to owners / weighted avg. diluted shares',
     'Разводнённая ПНА с учётом потенциальных акций'),

    ('EPS10300','Basic EPS — total (including discontinued)','Базовая ПНА — итого (вкл. прекращённую деят.)',
     LI, CA, CALC, 'EPS','Прибыль на акцию','IAS 33.66(a)','Note 30','','',
     'IS100000 attr. to owners / weighted avg. ordinary shares','',''),

    ('EPS10400','Diluted EPS — total (including discontinued)','Разводнённая ПНА — итого',
     LI, CA, CALC, 'EPS','Прибыль на акцию','IAS 33.66(b)','Note 30','','','','',''),
]


# ══════════════════════════════════════════════════════════════════════════════
# 03  CASH FLOW STATEMENT  (CF) — Indirect Method
# ══════════════════════════════════════════════════════════════════════════════

CF_ROWS = [
    # ── OPERATING ─────────────────────────────────────────────────────────────
    ('',       'OPERATING ACTIVITIES','ОПЕРАЦИОННАЯ ДЕЯТЕЛЬНОСТЬ', H, NA_SRC, NA_SRC,
     'Operating','Операционная','IAS 7.18(b)','','','','',''),

    ('CF10100','Profit/(loss) before tax','Прибыль/(убыток) до налогообложения',
     LI, CS, XRF, 'Operating','Операционная','IAS 7.18(b)','','+','',
     '= IS60000  (cross-reference from Income Statement)',
     '= IS60000 (ссылка из Отчёта о прибылях и убытках)'),

    ('',       'Adjustments for non-cash items:','Корректировки на неденежные статьи:', SH, NA_SRC, NA_SRC,
     'Operating – Adjustments','Операционная – Корректировки','IAS 7.20','','','','',''),

    ('CF10200','Depreciation and amortisation of PP&E and intangibles','Амортизация ОС и нематериальных активов',
     LI, AM, TBT, 'Operating','Операционная','IAS 7.20(b)','Note 5; Note 4','+','',
     'D&A charge for the period (add back as non-cash expense)',
     'Амортизационные отчисления за период (добавляется как неденежный расход)'),

    ('CF10300','Depreciation of right-of-use assets','Амортизация активов в форме права пользования',
     LI, AM, TBT, 'Operating','Операционная','IAS 7.20(b); IFRS 16','Note 6','+','',
     'IFRS 16 ROU asset depreciation (add back as non-cash)',
     'Амортизация ППА по МСФО 16 (неденежный расход)'),

    ('CF10400','Impairment losses / (reversals) on assets','Убытки от обесценения / (восстановление) активов',
     LI, AM, TBT, 'Operating','Операционная','IAS 7.20(b); IAS 36','','+/-','',
     'Goodwill, PP&E, intangible impairment losses (add back)',
     'Обесценение гудвила, ОС, НМА (добавляется обратно)'),

    ('CF10500','ECL charge on financial assets','Начисление ОКУ по финансовым активам',
     LI, AM, TBT, 'Operating','Операционная','IAS 7.20; IFRS 9.5.5','Note 8','+','',
     'Expected credit loss provision charge (non-cash, add back)',
     'Начисление резерва под ОКУ (неденежное, добавляется)'),

    ('CF10600','(Gain)/loss on disposal of non-current assets','(Прибыль)/убыток от выбытия внеоборотных активов',
     LI, AM, TBT, 'Operating','Операционная','IAS 7.20(b)','',' +/-','',
     'Remove investing gain/loss from operating section',
     'Исключение инвестиционной прибыли/убытка из операционного раздела'),

    ('CF10700','Finance income (adjustment)','Финансовые доходы (корректировка)',
     LI, CS, XRF, 'Operating','Операционная','IAS 7.20','','-','',
     'Remove IS50100 — classified in investing or operating per policy',
     'Убрать IS50100 — классифицируется в инвестиционной или операционной'),

    ('CF10800','Finance costs (adjustment)','Финансовые расходы (корректировка)',
     LI, CS, XRF, 'Operating','Операционная','IAS 7.20; IAS 23','','+','',
     'Add back IS50200 — actual cash paid shown separately as CF12100',
     'Вернуть IS50200 — фактически уплаченные показаны отдельно в CF12100'),

    ('CF10900','Share of (profit)/loss of associates and JVs','Доля (прибыли)/убытка ассоц. компаний и СП',
     LI, CS, XRF, 'Operating','Операционная','IAS 7.20','','+/-','',
     'Reverse IS50300+IS50400 equity method (non-cash). Dividends in investing.',
     'Убрать IS50300+IS50400 метод долевого участия (неден.). Дивиденды — в инвест.'),

    ('CF11000','Share-based payment expense','Расходы по вознаграждениям на основе акций',
     LI, AM, TBT, 'Operating','Операционная','IAS 7.20; IFRS 2','','+','',
     'Non-cash IFRS 2 expense (add back to reconcile profit to cash)',
     'Неденежный расход по МСФО 2 (добавляется при сверке прибыли с ДС)'),

    ('CF11050','Other non-cash adjustments','Прочие неденежные корректировки',
     LI, AM, TBT, 'Operating','Операционная','IAS 7.20','','+/-','',
     'Unrealised FX differences, other non-cash items',
     'Нереализованные курсовые разницы, прочие неденежные статьи'),

    ('',       'Changes in working capital:','Изменения в оборотном капитале:', SH, NA_SRC, NA_SRC,
     'Operating – Working Capital','Операционная – Оборотный капитал','IAS 7.20(a)','','','','',''),

    ('CF11100','(Increase)/decrease in inventories','(Увеличение)/уменьшение запасов',
     LI, AM, TBT, 'Operating – WC','Операционная – ОК','IAS 7.20(a)','','+/-','',
     'Change in TB_BALANCE of inventory accounts',
     'Изменение остатков счетов запасов по ОСВ'),

    ('CF11200','(Increase)/decrease in trade receivables','(Увеличение)/уменьшение торговой дебиторки',
     LI, AM, TBT, 'Operating – WC','Операционная – ОК','IAS 7.20(a)','','+/-','',
     'Change in gross AR (before ECL). See NOTE_RECV.',
     'Изменение валовой дебиторки (до ОКУ). См. NOTE_RECV.'),

    ('CF11300','(Increase)/decrease in other receivables and prepayments','(Увеличение)/уменьшение прочей дебиторки и авансов',
     LI, AM, TBT, 'Operating – WC','Операционная – ОК','IAS 7.20(a)','','+/-','','','',''),

    ('CF11400','Increase/(decrease) in trade payables','Увеличение/(уменьшение) торговой кредиторки',
     LI, AM, TBT, 'Operating – WC','Операционная – ОК','IAS 7.20(a)','','+/-','','','',''),

    ('CF11500','Increase/(decrease) in other payables and accruals','Увеличение/(уменьшение) прочей кредиторки и начислений',
     LI, AM, TBT, 'Operating – WC','Операционная – ОК','IAS 7.20(a)','','+/-','','','',''),

    ('CF11600','Increase/(decrease) in contract liabilities','Увеличение/(уменьшение) обязательств по договорам',
     LI, AM, TBT, 'Operating – WC','Операционная – ОК','IAS 7.20(a); IFRS 15','','+/-','',
     'IFRS 15 deferred revenue and advance payments from customers',
     'Отложенная выручка и авансы покупателей по МСФО 15'),

    ('CF11700','Increase/(decrease) in provisions','Увеличение/(уменьшение) резервов (денежные выплаты)',
     LI, AM, TBT, 'Operating – WC','Операционная – ОК','IAS 7.20(a); IAS 37','','+/-','',
     'Cash paid against provisions (warranty claims, legal settlements)',
     'Денежные выплаты по резервам (гарантийные претензии, урегулирование)'),

    ('CF12000','CASH GENERATED FROM OPERATIONS','ДЕНЕЖНЫЕ СРЕДСТВА, ГЕНЕРИРУЕМЫЕ ОТ ОПЕРАЦИЙ',
     ST, CA, CALC, 'Operating','Операционная','IAS 7.18','','+','',
     'CF10100 + all adjustments + working capital changes','',''),

    ('CF12100','Interest paid','Уплаченные проценты',
     LI, AM, JD, 'Operating','Операционная','IAS 7.31','',' -','',
     'Cash interest paid on borrowings and leases. IAS 7: operating or financing.',
     'Уплаченные проценты по займам и аренде. По МСФО 7: операц. или финанс.'),

    ('CF12200','Income taxes paid','Уплаченные налоги на прибыль',
     LI, AM, JD, 'Operating','Операционная','IAS 7.35','','-','',
     'Cash tax paid (current tax settlements). Generally operating.',
     'Уплаченные налоги (расчёты по текущему налогу). Обычно операционная.'),

    ('CF12300','NET CASH FROM/(USED IN) OPERATING ACTIVITIES','ЧИСТЫЕ ДС ОТ ОПЕРАЦИОННОЙ ДЕЯТЕЛЬНОСТИ',
     TO, CA, CALC, 'Operating','Операционная','IAS 7.18','','+','',
     'CF12000 - CF12100 - CF12200','',''),

    # ── INVESTING ─────────────────────────────────────────────────────────────
    ('',       'INVESTING ACTIVITIES','ИНВЕСТИЦИОННАЯ ДЕЯТЕЛЬНОСТЬ', H, NA_SRC, NA_SRC,
     'Investing','Инвестиционная','IAS 7.16','','','','',''),

    ('CF20100','Purchase of property, plant and equipment','Приобретение основных средств',
     LI, AM, JD, 'Investing','Инвестиционная','IAS 7.16(a)','Note 5','-','',
     'Cash paid for PP&E including deposits on assets. Cross-ref NOTE_PPE.',
     'Денежные выплаты за ОС, включая задатки. Ссылка NOTE_PPE.'),

    ('CF20200','Proceeds from disposal of PP&E','Поступления от выбытия ОС',
     LI, AM, JD, 'Investing','Инвестиционная','IAS 7.16(b)','Note 5','+','','','',''),

    ('CF20300','Purchase of intangible assets','Приобретение нематериальных активов',
     LI, AM, JD, 'Investing','Инвестиционная','IAS 7.16(a)','Note 4','-','',
     'Internal development costs capitalised + externally acquired intangibles',
     'Капитализированные расходы на разработку + приобретённые НМА'),

    ('CF20400','Purchase of investment property','Приобретение инвестиционной недвижимости',
     LI, AM, JD, 'Investing','Инвестиционная','IAS 7.16(a); IAS 40','Note 7','-','','','',''),

    ('CF20500','Proceeds from disposal of investment property','Поступления от выбытия инвестиционной недвижимости',
     LI, AM, JD, 'Investing','Инвестиционная','IAS 7.16(b); IAS 40','Note 7','+','','','',''),

    ('CF20600','Acquisition of subsidiaries, net of cash acquired','Приобретение дочерних компаний, за вычетом ДС',
     LI, AM, JD, 'Investing','Инвестиционная','IAS 7.39; IFRS 3','Note 31','-','',
     'Net cash paid for business combinations (gross purchase price less cash acquired)',
     'Чистые выплаты по объединениям бизнеса (цена минус ДС приобретённой компании)'),

    ('CF20700','Proceeds from disposal of subsidiaries, net of cash','Поступления от выбытия дочерних компаний, за вычетом ДС',
     LI, AM, JD, 'Investing','Инвестиционная','IAS 7.39; IFRS 3','Note 31','+','','','',''),

    ('CF20800','Investment in associates and joint ventures','Инвестиции в ассоциированные компании и СП',
     LI, AM, JD, 'Investing','Инвестиционная','IAS 7.16; IAS 28','Note 11; Note 12','-','','','',''),

    ('CF20900','Proceeds from disposal of associates and JVs','Поступления от выбытия ассоциированных компаний и СП',
     LI, AM, JD, 'Investing','Инвестиционная','IAS 7.16; IAS 28','Note 11; Note 12','+','','','',''),

    ('CF21000','Purchase of other financial assets','Приобретение прочих финансовых активов',
     LI, AM, JD, 'Investing','Инвестиционная','IAS 7.16(d); IFRS 9','Note 14','-','',
     'Debt securities, equity investments, term deposits >3m',
     'Долговые ценные бумаги, долевые инвестиции, депозиты >3 мес.'),

    ('CF21100','Proceeds from disposal/maturity of financial assets','Поступления от выбытия/погашения фин. активов',
     LI, AM, JD, 'Investing','Инвестиционная','IAS 7.16(e); IFRS 9','Note 14','+','','','',''),

    ('CF21200','Loans granted to third parties / related parties','Займы предоставленные третьим/связанным лицам',
     LI, AM, JD, 'Investing','Инвестиционная','IAS 7.16(f)','','-','','','',''),

    ('CF21300','Repayment of loans granted','Погашение займов выданных',
     LI, AM, JD, 'Investing','Инвестиционная','IAS 7.16(f)','','+','','','',''),

    ('CF21400','Interest received','Полученные проценты',
     LI, AM, JD, 'Investing','Инвестиционная','IAS 7.33','','+','',
     'Cash interest received. IAS 7: operating or investing.',
     'Полученные проценты. МСФО 7: операционная или инвестиционная.'),

    ('CF21500','Dividends received','Полученные дивиденды',
     LI, AM, JD, 'Investing','Инвестиционная','IAS 7.34; IAS 28','','+','',
     'Cash dividends from associates, JVs, equity investments.',
     'Денежные дивиденды от ассоц. компаний, СП, долевых инвестиций.'),

    ('CF21600','NET CASH FROM/(USED IN) INVESTING ACTIVITIES','ЧИСТЫЕ ДС ОТ / (ИСПОЛЬЗОВАННЫЕ В) ИНВЕСТ. ДЕЯТЕЛЬНОСТИ',
     TO, CA, CALC, 'Investing','Инвестиционная','IAS 7.16','','','',
     'CF20100+CF20200+...+CF21500','',''),

    # ── FINANCING ─────────────────────────────────────────────────────────────
    ('',       'FINANCING ACTIVITIES','ФИНАНСОВАЯ ДЕЯТЕЛЬНОСТЬ', H, NA_SRC, NA_SRC,
     'Financing','Финансовая','IAS 7.17','','','','',''),

    ('CF30100','Proceeds from issue of ordinary shares','Поступления от выпуска обыкновенных акций',
     LI, AM, JD, 'Financing','Финансовая','IAS 7.17(a)','Note 22','+','','','',''),

    ('CF30200','Purchase of treasury shares','Выкуп собственных акций',
     LI, AM, JD, 'Financing','Финансовая','IAS 7.17(a)','Note 22','-','','','',''),

    ('CF30300','Proceeds from borrowings','Поступления от полученных займов',
     LI, AM, JD, 'Financing','Финансовая','IAS 7.17(b)','Note 16','+','',
     'New bank loans, bonds issued, other debt drawdowns',
     'Новые банковские кредиты, выпуск облигаций, прочие займы'),

    ('CF30400','Repayment of borrowings','Погашение займов',
     LI, AM, JD, 'Financing','Финансовая','IAS 7.17(d)','Note 16','-','',
     'Scheduled and early repayments of bank loans, bonds',
     'Плановое и досрочное погашение кредитов, облигаций'),

    ('CF30500','Payment of principal on lease liabilities','Выплата основного долга по обязательствам аренды',
     LI, AM, JD, 'Financing','Финансовая','IAS 7.17; IFRS 16.50(b)','Note 6','-','',
     'IFRS 16 lease liability principal repayment (financing activity)',
     'Погашение основного долга по аренде МСФО 16 (финансовая деятельность)'),

    ('CF30600','Payment of interest on lease liabilities','Выплата процентов по обязательствам аренды',
     LI, AM, JD, 'Financing','Финансовая','IAS 7.31; IFRS 16.50(b)','Note 6','-','',
     'IFRS 16 lease interest paid (classified per IAS 7.31 policy)',
     'Проценты по аренде МСФО 16 (классификация по учётной политике)'),

    ('CF30700','Dividends paid to owners of the parent','Дивиденды, выплаченные акционерам',
     LI, AM, JD, 'Financing','Финансовая','IAS 7.34','Note 22','-','',
     'Cash dividends paid to ordinary shareholders',
     'Денежные дивиденды, выплаченные акционерам'),

    ('CF30800','Dividends paid to non-controlling interests','Дивиденды, выплаченные неконтролирующим долям',
     LI, AM, JD, 'Financing','Финансовая','IAS 7.34; IFRS 10','Note 24','-','','','',''),

    ('CF30900','NET CASH FROM/(USED IN) FINANCING ACTIVITIES','ЧИСТЫЕ ДС ОТ / (ИСПОЛЬЗОВАННЫЕ В) ФИНАНСОВОЙ ДЕЯТЕЛЬНОСТИ',
     TO, CA, CALC, 'Financing','Финансовая','IAS 7.17','','','',
     'CF30100+CF30200+...+CF30800','',''),

    # ── NET CHANGE ────────────────────────────────────────────────────────────
    ('',       'NET CHANGE IN CASH AND CASH EQUIVALENTS','ЧИСТОЕ ИЗМЕНЕНИЕ ДЕНЕЖНЫХ СРЕДСТВ', H, NA_SRC, NA_SRC,
     'Net Change','Чистое изменение','IAS 7.45','','','','',''),

    ('CF40000','Net increase/(decrease) in cash and cash equivalents','Чистое увеличение/(уменьшение) ДС и эквивалентов',
     ST, CA, CALC, 'Net Change','Чистое изменение','IAS 7.45','','','',
     'CF12300 + CF21600 + CF30900','',''),

    ('CF40100','Effect of exchange rate changes on cash held','Влияние изменений обменного курса на ДС',
     LI, AM, JD, 'Net Change','Чистое изменение','IAS 7.28','','+/-','',
     'FX effect on cash and cash equivalents held in foreign currency',
     'Курсовые разницы по ДС, выраженным в иностранной валюте'),

    ('CF40200','Cash and cash equivalents at beginning of period','ДС и эквиваленты на начало периода',
     LI, CS, XRF, 'Net Change','Чистое изменение','IAS 7.45','','+','',
     '= BS10100 at prior period-end  (cross-reference)',
     '= BS10100 на конец предыдущего периода (ссылка)'),

    ('CF40300','CASH AND CASH EQUIVALENTS AT END OF PERIOD','ДС И ЭКВИВАЛЕНТЫ НА КОНЕЦ ПЕРИОДА',
     TO, CA, CALC, 'Net Change','Чистое изменение','IAS 7.45','','+','',
     'CF40000 + CF40100 + CF40200  →  MUST EQUAL BS10100',
     'Должно равняться BS10100 (Балансу)','= BS10100'),
]


# ══════════════════════════════════════════════════════════════════════════════
# 04  STATEMENT OF CHANGES IN EQUITY  (SCE)
# Equity components as columns are noted in Comments.
# Rows repeat for Prior Period (PP) and Current Period (CP).
# ══════════════════════════════════════════════════════════════════════════════

SCE_ROWS = [
    ('',       'EQUITY COMPONENTS (columns in actual statement):',
     'КОМПОНЕНТЫ КАПИТАЛА (колонки в фактическом отчёте):',
     SH, NA_SRC, NA_SRC, '','','IAS 1.106','','','',
     'SC=Share Capital | SP=Share Premium | TS=Treasury Shares | RE=Retained Earnings | '
     'RR=Revaluation Reserve | FX=FX Translation | HG=Hedge Reserve | FV=FVOCI Reserve | '
     'OR=Other Reserves | PAR=Attr.to Parent | NCI=Non-ctrl Interests | TEQ=Total Equity',
     'SC=Уст.кап. | SP=Эмис.доход | TS=Казн.акции | RE=Нераспр.прибыль | '
     'RR=Резерв переоц. | FX=Курс.разн. | HG=Хедж | FV=ССПСД | OR=Проч.рез. | PAR=Акционеры | NCI=НКД | TEQ=Итого'),

    # ── PRIOR PERIOD ──────────────────────────────────────────────────────────
    ('',       '─── PRIOR PERIOD / ПРЕДЫДУЩИЙ ПЕРИОД ───', '─── PRIOR PERIOD / ПРЕДЫДУЩИЙ ПЕРИОД ───',
     H, NA_SRC, NA_SRC, 'Prior Period','Предыдущий период','IAS 1.106','','','','',''),

    ('SCE10100','Opening balance (as previously reported)','Остаток на начало периода (ранее отражённый)',
     RO, AM, TB, 'Prior Period','Предыдущий период','IAS 1.106(b)','','+','',
     'All equity components: SC+SP+TS+RE+RR+FX+HG+FV+OR+NCI',
     'Все компоненты капитала'),

    ('SCE10200','Effect of prior period errors (IAS 8)','Влияние ошибок прошлых периодов (МСФО 8)',
     RM, AM, JD, 'Prior Period','Предыдущий период','IAS 1.106(b); IAS 8.42','','+/-','',
     'Correction of material prior period errors → affects RE (and tax)',
     'Исправление существенных ошибок прошлых периодов → влияет на RE'),

    ('SCE10300','Effect of changes in accounting policy (IAS 8)','Влияние изменений учётной политики (МСФО 8)',
     RM, AM, JD, 'Prior Period','Предыдущий период','IAS 1.106(b); IAS 8.22','','+/-','',
     'Retrospective restatement for policy changes (e.g. first adoption adjustments)',
     'Ретроспективный пересчёт при изменении политики (напр. МСФО 16 переход)'),

    ('SCE10400','RESTATED OPENING BALANCE','СКОРРЕКТИРОВАННЫЙ ОСТАТОК НА НАЧАЛО',
     ST, CA, CALC, 'Prior Period','Предыдущий период','IAS 1.106(b)','','+','',
     'SCE10100 + SCE10200 + SCE10300','',''),

    ('',       'Comprehensive income — Prior Period','Совокупный доход — предыдущий период',
     SH, NA_SRC, NA_SRC, 'Prior Period – CI','Предыдущий период – ССД','IAS 1.106(d)(i)','','','','',''),

    ('SCE20100','Profit/(loss) for the prior period','Прибыль/(убыток) за предыдущий период',
     RM, CS, XRF, 'Prior Period – CI','Предыдущий период – ССД','IAS 1.106(d)(i)','','+','',
     '= IS100000 (prior year) → affects RE only',
     '= IS100000 (предыдущий год) → влияет только на RE'),

    ('SCE20200','Other comprehensive income — prior period','Прочий совокупный доход — предыдущий период',
     RM, CS, XRF, 'Prior Period – CI','Предыдущий период – ССД','IAS 1.106(d)(ii)','','+/-','',
     '= OCI30000 (prior year) → affects RR/FX/HG/FV/OR by component',
     '= OCI30000 (предыдущий год) → влияет на RR/FX/HG/FV/OR'),

    ('SCE20300','TOTAL COMPREHENSIVE INCOME — PRIOR PERIOD','ИТОГО СОВОКУПНЫЙ ДОХОД — ПРЕДЫДУЩИЙ ПЕРИОД',
     ST, CA, CALC, 'Prior Period – CI','Предыдущий период – ССД','IAS 1.106(d)','','+','',
     'SCE20100 + SCE20200','= OCI40000 prior year','= OCI40000 предыдущий год'),

    ('',       'Transactions with owners — Prior Period','Операции с владельцами — предыдущий период',
     SH, NA_SRC, NA_SRC, 'Prior Period – Owners','Предыдущий период – Владельцы','IAS 1.106(d)(iii)','','','','',''),

    ('SCE30100','Issue of ordinary shares','Выпуск обыкновенных акций',
     RM, AM, JD, 'Prior Period – Owners','Предыдущий период – Владельцы','IAS 1.106(d)(iii)','Note 22','+','',
     'Affects SC (par value) and SP (premium). Cash received = CF30100.',
     'Влияет на SC (номинал) и SP (премия). ДС = CF30100.'),

    ('SCE30200','Share-based payment transactions','Вознаграждения на основе акций',
     RM, AM, TBT, 'Prior Period – Owners','Предыдущий период – Владельцы','IAS 1.106(d)(iii); IFRS 2','Note 22','+','',
     'IFRS 2 equity-settled share-based payment → OR (share-based payment reserve)',
     'МСФО 2 вознаграждения с расчётом акциями → OR'),

    ('SCE30300','Dividends declared to owners of parent','Объявленные дивиденды акционерам',
     RM, AM, JD, 'Prior Period – Owners','Предыдущий период – Владельцы','IAS 1.107','Note 22','-','',
     'Affects RE. Cash paid = CF30700. IAS 1.107: disclosed separately.',
     'Влияет на RE. Уплата = CF30700.'),

    ('SCE30400','Dividends to non-controlling interests','Дивиденды неконтролирующим долям',
     RM, AM, JD, 'Prior Period – Owners','Предыдущий период – Владельцы','IAS 1.107; IFRS 10','Note 24','-','',
     'Affects NCI. Cash paid = CF30800.',
     'Влияет на NCI. Уплата = CF30800.'),

    ('SCE30500','Purchase of treasury shares','Выкуп собственных акций',
     RM, AM, JD, 'Prior Period – Owners','Предыдущий период – Владельцы','IAS 1.106(d)(iii); IAS 32','Note 22','-','',
     'Affects TS (deducted from equity). Cash paid = CF30200.',
     'Влияет на TS (вычитается из капитала). Уплата = CF30200.'),

    ('SCE30600','Acquisition of NCI without loss of control','Приобретение НКД без потери контроля',
     RM, AM, JD, 'Prior Period – Owners','Предыдущий период – Владельцы','IFRS 10.23; IAS 27','Note 24','+/-','',
     'Difference between consideration and NCI carrying amount → equity (RE or OR)',
     'Разница между возмещением и балансовой стоимостью НКД → капитал'),

    ('SCE30700','Disposal of subsidiary (NCI derecognised)','Выбытие дочерней компании (НКД списана)',
     RM, AM, JD, 'Prior Period – Owners','Предыдущий период – Владельцы','IFRS 10','Note 31','+/-','',
     'NCI balance derecognised; disposal gain/loss in P&L',
     'НКД списывается; прибыль/убыток от выбытия в ОПУ'),

    ('SCE30800','Transfer between reserves','Перенос между резервами',
     RM, AM, JD, 'Prior Period – Owners','Предыдущий период – Владельцы','IAS 1.106','Note 22','+/-','',
     'E.g. transfer of revaluation reserve to RE on depreciation/disposal',
     'Напр. перенос резерва переоценки в RE при амортизации/выбытии'),

    ('SCE30900','TOTAL TRANSACTIONS WITH OWNERS — PRIOR PERIOD','ИТОГО ОПЕРАЦИИ С ВЛАДЕЛЬЦАМИ — ПРЕДЫДУЩИЙ ПЕРИОД',
     ST, CA, CALC, 'Prior Period – Owners','Предыдущий период – Владельцы','IAS 1.106(d)(iii)','','+/-','',
     'SCE30100+...+SCE30800','',''),

    ('SCE40000','CLOSING BALANCE — PRIOR PERIOD','ОСТАТОК НА КОНЕЦ ПРЕДЫДУЩЕГО ПЕРИОДА',
     TO, CA, CALC, 'Prior Period','Предыдущий период','IAS 1.106(c)','','+','',
     'SCE10400 + SCE20300 + SCE30900  →  MUST EQUAL BS equity (prior year end)',
     'Должно равняться капиталу по Балансу на конец предыдущего года',
     '= BS41200 prior period'),

    # ── CURRENT PERIOD ────────────────────────────────────────────────────────
    ('',       '─── CURRENT PERIOD / ТЕКУЩИЙ ПЕРИОД ───', '─── CURRENT PERIOD / ТЕКУЩИЙ ПЕРИОД ───',
     H, NA_SRC, NA_SRC, 'Current Period','Текущий период','IAS 1.106','','','','',''),

    ('SCE50100','Opening balance (= prior period closing)','Остаток на начало текущего периода',
     RO, CS, XRF, 'Current Period','Текущий период','IAS 1.106(b)','','+','',
     '= SCE40000 (prior period closing balance)',
     '= SCE40000 (остаток на конец предыдущего периода)'),

    ('SCE50200','Effect of changes in accounting policy / errors','Изменения учётной политики / ошибки',
     RM, AM, JD, 'Current Period','Текущий период','IAS 1.106(b); IAS 8','','+/-','','','',''),

    ('SCE50300','RESTATED OPENING BALANCE — CURRENT PERIOD','СКОРРЕКТИРОВАННЫЙ ОСТАТОК НА НАЧАЛО (ТЕКУЩИЙ ГОД)',
     ST, CA, CALC, 'Current Period','Текущий период','IAS 1.106(b)','','+','',
     'SCE50100 + SCE50200','',''),

    ('SCE60100','Profit/(loss) for the current period','Прибыль/(убыток) за текущий период',
     RM, CS, XRF, 'Current Period – CI','Текущий период – ССД','IAS 1.106(d)(i)','','+','',
     '= IS100000 (current year) → affects RE',
     '= IS100000 (текущий год) → влияет на RE'),

    ('SCE60200','Other comprehensive income — current period','Прочий совокупный доход — текущий период',
     RM, CS, XRF, 'Current Period – CI','Текущий период – ССД','IAS 1.106(d)(ii)','','+/-','',
     '= OCI30000 (current year) → affects RR/FX/HG/FV by component',
     '= OCI30000 (текущий год)'),

    ('SCE60300','TOTAL COMPREHENSIVE INCOME — CURRENT PERIOD','ИТОГО СОВОКУПНЫЙ ДОХОД — ТЕКУЩИЙ ПЕРИОД',
     ST, CA, CALC, 'Current Period – CI','Текущий период – ССД','IAS 1.106(d)','','+','',
     'SCE60100 + SCE60200','',''),

    ('SCE70100','Issue of ordinary shares','Выпуск обыкновенных акций',
     RM, AM, JD, 'Current Period – Owners','Текущий период – Владельцы','IAS 1.106(d)(iii)','Note 22','+','','','',''),

    ('SCE70200','Share-based payment transactions','Вознаграждения на основе акций',
     RM, AM, TBT, 'Current Period – Owners','Текущий период – Владельцы','IFRS 2','Note 22','+','','','',''),

    ('SCE70300','Dividends declared to owners of parent','Дивиденды акционерам',
     RM, AM, JD, 'Current Period – Owners','Текущий период – Владельцы','IAS 1.107','Note 22','-','','','',''),

    ('SCE70400','Dividends to non-controlling interests','Дивиденды НКД',
     RM, AM, JD, 'Current Period – Owners','Текущий период – Владельцы','IFRS 10','Note 24','-','','','',''),

    ('SCE70500','Purchase of treasury shares','Выкуп собственных акций',
     RM, AM, JD, 'Current Period – Owners','Текущий период – Владельцы','IAS 32','Note 22','-','','','',''),

    ('SCE70600','Acquisition / disposal of NCI','Приобретение / выбытие НКД',
     RM, AM, JD, 'Current Period – Owners','Текущий период – Владельцы','IFRS 10.23','Note 24','+/-','','','',''),

    ('SCE70700','Transfer between reserves','Перенос между резервами',
     RM, AM, JD, 'Current Period – Owners','Текущий период – Владельцы','IAS 1.106','Note 22','+/-','','','',''),

    ('SCE70800','TOTAL TRANSACTIONS WITH OWNERS — CURRENT PERIOD','ИТОГО ОПЕРАЦИИ С ВЛАДЕЛЬЦАМИ — ТЕКУЩИЙ ПЕРИОД',
     ST, CA, CALC, 'Current Period – Owners','Текущий период – Владельцы','IAS 1.106(d)(iii)','','+/-','',
     'SCE70100+...+SCE70700','',''),

    ('SCE80000','CLOSING BALANCE — CURRENT PERIOD','ОСТАТОК НА КОНЕЦ ТЕКУЩЕГО ПЕРИОДА',
     TO, CA, CALC, 'Current Period','Текущий период','IAS 1.106(c)','','+','',
     'SCE50300 + SCE60300 + SCE70800  →  MUST EQUAL BS41200 (current period)',
     'Должно равняться BS41200 (текущий период)',
     '= BS41200 current period'),
]


# ══════════════════════════════════════════════════════════════════════════════
# 05  MOVEMENTS MAPPING  (multi-sheet workbook)
# ══════════════════════════════════════════════════════════════════════════════

def ppe_rollforward(prefix, code_prefix, asset_class_label):
    """Generic rollforward template for IAS 16 / IAS 38 / IAS 40"""
    p = code_prefix
    return [
        ('',  f'── {asset_class_label} ──', f'── {asset_class_label} ──',
         RH, NA_SRC, NA_SRC, '', '', '', '', '', '', '', ''),
        # Gross cost
        ('',  'GROSS COST / COST', 'ПЕРВОНАЧАЛЬНАЯ СТОИМОСТЬ', SH, NA_SRC, NA_SRC,
         'Gross Cost', 'Первонач. стоимость', '', '', '', '', '', ''),
        (f'{p}10100', 'Gross cost — opening balance', 'Первонач. стоимость — начало периода',
         RO, AM, TB, 'Gross Cost', 'Первонач. стоимость', 'IAS 16.73(d)', '', '+', '',
         f'= {p}10800 prior period', f'= {p}10800 предыдущего периода'),
        (f'{p}10200', 'Additions', 'Поступления',
         RM, AM, JD, 'Gross Cost', 'Первонач. стоимость', 'IAS 16.73(e)(i)', '', '+', '',
         'Cash capex + capitalised borrowing costs (IAS 23)',
         'Капвложения + капитализированные фин. расходы (МСФО 23)'),
        (f'{p}10300', 'Disposals (cost)', 'Выбытие (первонач. стоимость)',
         RM, AM, JD, 'Gross Cost', 'Первонач. стоимость', 'IAS 16.73(e)(ii)', '', '-', '',
         'Cost of assets disposed/scrapped', 'Первонач. стоимость выбывших/ликвидированных активов'),
        (f'{p}10400', 'Transfers from construction in progress', 'Переводы из незавершённого строительства',
         RM, AM, JD, 'Gross Cost', 'Первонач. стоимость', 'IAS 16.73(e)', '', '+/-', '', '', ''),
        (f'{p}10500', 'Transfers to/from investment property', 'Переводы в/из инвестиционной недвижимости',
         RM, AM, JD, 'Gross Cost', 'Первонач. стоимость', 'IAS 40.57; IAS 16.73(e)', '', '+/-', '', '', ''),
        (f'{p}10600', 'Reclassified as held for sale', 'Переклассификация в активы для продажи',
         RM, AM, JD, 'Gross Cost', 'Первонач. стоимость', 'IFRS 5.15', '', '-', '', '', ''),
        (f'{p}10700', 'FX translation differences (cost)', 'Курсовые разницы (первонач. стоимость)',
         RM, CA, JD, 'Gross Cost', 'Первонач. стоимость', 'IAS 21.39(b)', '', '+/-', '', '', ''),
        (f'{p}10800', 'Gross cost — closing balance', 'Первонач. стоимость — конец периода',
         RC, CA, CALC, 'Gross Cost', 'Первонач. стоимость', 'IAS 16.73(d)', '', '+', '',
         f'{p}10100+{p}10200-{p}10300±{p}10400±{p}10500-{p}10600±{p}10700', ''),
        # Accumulated depreciation
        ('',  'ACCUMULATED DEPRECIATION & IMPAIRMENT', 'НАКОПЛ. АМОРТИЗАЦИЯ И ОБЕСЦЕНЕНИЕ',
         SH, NA_SRC, NA_SRC, 'Accum. Dep.', 'Накопл. амортизация', '', '', '', '', '', ''),
        (f'{p}20100', 'Accumulated depreciation — opening', 'Накопл. амортизация — начало',
         RO, AM, TB, 'Accum. Dep.', 'Накопл. амортизация', 'IAS 16.73(d)', '', '-', '',
         f'= {p}20800 prior period', ''),
        (f'{p}20200', 'Depreciation charge for the period', 'Амортизация за период',
         RM, AM, TBT, 'Accum. Dep.', 'Накопл. амортизация', 'IAS 16.73(e)(vii)', '', '-', '',
         'Cross-ref: IS depreciation line in expenses note',
         'Ссылка: строка амортизации в примечании расходов'),
        (f'{p}20300', 'Impairment losses recognised', 'Признанные убытки от обесценения',
         RM, AM, TBT, 'Accum. Dep.', 'Накопл. амортизация', 'IAS 36.130(d); IAS 16.73(e)(iv)', '', '-', '', '', ''),
        (f'{p}20400', 'Reversals of impairment', 'Восстановление убытков от обесценения',
         RM, AM, TBT, 'Accum. Dep.', 'Накопл. амортизация', 'IAS 36.130(d); IAS 16.73(e)(v)', '', '+', '', '', ''),
        (f'{p}20500', 'Eliminated on disposals', 'Амортизация выбывших активов',
         RM, AM, JD, 'Accum. Dep.', 'Накопл. амортизация', 'IAS 16.73(e)(ii)', '', '+', '', '', ''),
        (f'{p}20600', 'Reclassified as held for sale', 'Переклассификация',
         RM, AM, JD, 'Accum. Dep.', 'Накопл. амортизация', 'IFRS 5.15', '', '+', '', '', ''),
        (f'{p}20700', 'FX translation differences (accum. dep.)', 'Курсовые разницы (накопл. амортизация)',
         RM, CA, JD, 'Accum. Dep.', 'Накопл. амортизация', 'IAS 21.39(b)', '', '+/-', '', '', ''),
        (f'{p}20800', 'Accumulated depreciation — closing', 'Накопл. амортизация — конец',
         RC, CA, CALC, 'Accum. Dep.', 'Накопл. амортизация', 'IAS 16.73(d)', '', '-', '',
         f'{p}20100+{p}20200+{p}20300-{p}20400-{p}20500+{p}20600±{p}20700', ''),
        # NBV
        ('',  'NET BOOK VALUE', 'ОСТАТОЧНАЯ СТОИМОСТЬ', SH, NA_SRC, NA_SRC,
         'NBV', 'Остаточная стоимость', '', '', '', '', '', ''),
        (f'{p}30100', 'Net book value — opening', 'Остаточная стоимость — начало',
         LI, CA, CALC, 'NBV', 'Остаточная стоимость', 'IAS 16.73(d)', '', '+', '',
         f'{p}10100 - {p}20100', ''),
        (f'{p}30200', 'NET BOOK VALUE — CLOSING', 'ОСТАТОЧНАЯ СТОИМОСТЬ — КОНЕЦ',
         TO, CS, CALC, 'NBV', 'Остаточная стоимость', 'IAS 16.73(d)', '', '+', '',
         f'{p}10800 - {p}20800  →  MUST EQUAL BS carrying amount',
         f'Должно совпадать с балансовой стоимостью в BS'),
    ]


PPE_ROWS = [
    ('',  'PROPERTY, PLANT AND EQUIPMENT — IAS 16',
     'ОСНОВНЫЕ СРЕДСТВА — МСФО (IAS) 16',
     H, NA_SRC, NA_SRC, '', '', 'IAS 16', 'Note 5', '', '', '', ''),
    # Rollforward by class
    *ppe_rollforward('PPE', 'PPE', 'LAND & BUILDINGS / ЗЕМЛЯ И ЗДАНИЯ'),
    # Asset class breakdown note
    ('',  'ASSET CLASS BREAKDOWN (closing NBV)', 'РАЗБИВКА ПО КЛАССАМ АКТИВОВ (остат. стоимость)',
     SH, NA_SRC, NA_SRC, 'Breakdown', 'Разбивка', 'IAS 16.73(a)', '', '', '', '', ''),
    ('PPE40100','Land and buildings','Земля и здания',
     DI, AM, TB, 'Breakdown','Разбивка','IAS 16.73(a)','Note 5','+','','','',''),
    ('PPE40200','Plant and machinery','Машины и оборудование',
     DI, AM, TB, 'Breakdown','Разбивка','IAS 16.73(a)','Note 5','+','','','',''),
    ('PPE40300','Vehicles','Транспортные средства',
     DI, AM, TB, 'Breakdown','Разбивка','IAS 16.73(a)','Note 5','+','','','',''),
    ('PPE40400','IT equipment and software','ИТ-оборудование и программное обеспечение',
     DI, AM, TB, 'Breakdown','Разбивка','IAS 16.73(a)','Note 5','+','','','',''),
    ('PPE40500','Construction in progress (CIP)','Незавершённое строительство',
     DI, AM, TB, 'Breakdown','Разбивка','IAS 16.73(d)','Note 5','+','',
     'CIP: no depreciation. Transfer to PP&E class on completion.',
     'НЗС: амортизация не начисляется. Перевод при завершении.'),
    ('PPE40600','Other PP&E','Прочие ОС',
     DI, AM, TB, 'Breakdown','Разбивка','IAS 16.73(a)','Note 5','+','','','',''),
    ('PPE40700','TOTAL NET BOOK VALUE','ИТОГО ОСТАТОЧНАЯ СТОИМОСТЬ',
     TO, CS, CALC, 'Breakdown','Разбивка','IAS 16.73(d)','Note 5','+','',
     'PPE40100+...+PPE40600  →  = BS20100','= BS20100'),
    # Additional disclosures
    ('',  'ADDITIONAL DISCLOSURES (IAS 16)', 'ДОПОЛНИТЕЛЬНЫЕ РАСКРЫТИЯ (МСФО 16)',
     SH, NA_SRC, NA_SRC, 'Disclosures', 'Раскрытия', 'IAS 16.74', '', '', '', '', ''),
    ('PPE50100','Carrying amount of PP&E pledged as security','Балансовая стоимость ОС в залоге',
     NA, NA_SRC, EXT, 'Disclosures','Раскрытия','IAS 16.74(a)','Note 5','','','Quantitative disclosure','Количественное раскрытие'),
    ('PPE50200','Capital commitments (contracted but not yet incurred)','Капитальные обязательства (заключённые)',
     NA, NA_SRC, EXT, 'Disclosures','Раскрытия','IAS 16.74(c)','Note 5','','','From purchase orders / contracts','Из договоров / заказов на покупку'),
    ('PPE50300','Capitalised borrowing costs','Капитализированные финансовые расходы',
     NA, NA_SRC, JD, 'Disclosures','Раскрытия','IAS 23.26','Note 5','','','Rate and amount capitalised','Ставка и сумма капитализации'),
    ('PPE50400','Revaluation model: fair value date, method, assumptions','Модель переоценки: дата, метод, допущения',
     NA, NA_SRC, EXT, 'Disclosures','Раскрытия','IAS 16.77','Note 5','','','If revaluation model used','Если применяется модель переоценки'),
    ('PPE50500','Useful lives / depreciation rates used','Сроки полезного использования / ставки амортизации',
     NA, NA_SRC, NA_SRC, 'Disclosures','Раскрытия','IAS 16.73(b)(c)','Note 1; Note 5','','','Accounting policy disclosure','Раскрытие учётной политики'),
]

IA_ROWS = [
    ('',  'INTANGIBLE ASSETS — IAS 38', 'НЕМАТЕРИАЛЬНЫЕ АКТИВЫ — МСФО (IAS) 38',
     H, NA_SRC, NA_SRC, '', '', 'IAS 38', 'Note 4', '', '', '', ''),
    *ppe_rollforward('IA', 'IA', 'INTANGIBLE ASSETS / НЕМАТЕРИАЛЬНЫЕ АКТИВЫ'),
    ('',  'ASSET CLASS BREAKDOWN', 'РАЗБИВКА ПО КЛАССАМ',
     SH, NA_SRC, NA_SRC, 'Breakdown', 'Разбивка', 'IAS 38.118(a)', '', '', '', '', ''),
    ('IA40100','Goodwill (before impairment)','Деловая репутация (до обесценения)',
     DI, AM, TB, 'Breakdown','Разбивка','IAS 38.118; IFRS 3','Note 4','+','',
     'Separately presented; impairment tested annually (IAS 36)','Ежегодный тест на обесценение'),
    ('IA40200','Customer relationships','Отношения с клиентами',
     DI, AM, TB, 'Breakdown','Разбивка','IAS 38.118(a)','Note 4','+','','Finite life — amortised','Конечный срок — амортизируется'),
    ('IA40300','Patents and trademarks','Патенты и торговые марки',
     DI, AM, TB, 'Breakdown','Разбивка','IAS 38.118(a)','Note 4','+','','',''),
    ('IA40400','Licences and franchise rights','Лицензии и права по франшизе',
     DI, AM, TB, 'Breakdown','Разбивка','IAS 38.118(a)','Note 4','+','','',''),
    ('IA40500','Computer software (capitalised)','Программное обеспечение (капитализированное)',
     DI, AM, TB, 'Breakdown','Разбивка','IAS 38.118(a)','Note 4','+','','',''),
    ('IA40600','Development costs (capitalised)','Расходы на разработку (капитализированные)',
     DI, AM, TB, 'Breakdown','Разбивка','IAS 38.57; IAS 38.118(a)','Note 4','+','',
     'Criteria for capitalisation: IAS 38.57(a)-(f)','Критерии капитализации: МСФО 38.57(a)-(f)'),
    ('IA40700','Indefinite-life intangibles (other)','НМА с неопределённым сроком (прочие)',
     DI, AM, TB, 'Breakdown','Разбивка','IAS 38.118(a); IAS 36','Note 4','+','',
     'No amortisation; annual impairment test required','Не амортизируются; ежегодный тест на обесценение'),
    ('IA40800','TOTAL NET BOOK VALUE','ИТОГО ОСТАТОЧНАЯ СТОИМОСТЬ',
     TO, CS, CALC, 'Breakdown','Разбивка','IAS 38.118(d)','Note 4','+','',
     'IA40100+...+IA40700  →  includes BS20400 (goodwill) + BS20500 (other IA)',
     '= BS20400 + BS20500'),
    ('',  'ADDITIONAL DISCLOSURES', 'ДОПОЛНИТЕЛЬНЫЕ РАСКРЫТИЯ',
     SH, NA_SRC, NA_SRC, 'Disclosures', 'Раскрытия', 'IAS 38.118', '', '', '', '', ''),
    ('IA50100','Amortisation method and useful life','Метод амортизации и срок полезного использования',
     NA, NA_SRC, NA_SRC, 'Disclosures','Раскрытия','IAS 38.118(b)(c)','Note 1; Note 4','','','Policy note','Примечание по политике'),
    ('IA50200','R&D expenses recognised in profit or loss','Расходы на НИОКР в ОПУ',
     LI, AM, TBT, 'Disclosures','Раскрытия','IAS 38.126','Note 28','-','',
     'Cross-ref: IS30300 R&D line','= IS30300'),
]

LEASES_ROU_ROWS = [
    ('',  'RIGHT-OF-USE ASSETS — IFRS 16', 'АКТИВЫ В ФОРМЕ ПРАВА ПОЛЬЗОВАНИЯ — МСФО (IFRS) 16',
     H, NA_SRC, NA_SRC, '', '', 'IFRS 16', 'Note 6', '', '', '', ''),
    *ppe_rollforward('LR', 'LR', 'RIGHT-OF-USE ASSETS / АКТИВЫ ППА'),
    ('',  'ROU ASSET CLASS BREAKDOWN', 'РАЗБИВКА ППА ПО КЛАССАМ',
     SH, NA_SRC, NA_SRC, 'Breakdown', 'Разбивка', 'IFRS 16.53(j)', '', '', '', '', ''),
    ('LR40100','Properties (buildings, land)','Недвижимость (здания, земля)',
     DI, AM, TB, 'Breakdown','Разбивка','IFRS 16.53(j)','Note 6','+','','',''),
    ('LR40200','Vehicles and transport','Транспортные средства',
     DI, AM, TB, 'Breakdown','Разбивка','IFRS 16.53(j)','Note 6','+','','',''),
    ('LR40300','Plant and equipment (leased)','Машины и оборудование (арендованные)',
     DI, AM, TB, 'Breakdown','Разбивка','IFRS 16.53(j)','Note 6','+','','',''),
    ('LR40400','Other right-of-use assets','Прочие ППА',
     DI, AM, TB, 'Breakdown','Разбивка','IFRS 16.53(j)','Note 6','+','','',''),
    ('LR40500','TOTAL ROU ASSETS','ИТОГО ППА',
     TO, CS, CALC, 'Breakdown','Разбивка','IFRS 16.47(a)','Note 6','+','',
     'LR40100+...+LR40400  →  = BS20200','= BS20200'),
    ('',  'IFRS 16 P&L CHARGES', 'СТАТЬИ МСФО 16 В ОПУ',
     SH, NA_SRC, NA_SRC, 'P&L Impact', 'Влияние на ОПУ', 'IFRS 16.53', '', '', '', '', ''),
    ('LR50100','Depreciation charge on ROU assets','Амортизация ППА',
     LI, AM, TBT, 'P&L Impact','Влияние на ОПУ','IFRS 16.53(a)','Note 6','-','',
     'Included in operating expenses (by function/nature)','В операционных расходах'),
    ('LR50200','Interest expense on lease liabilities','Процентные расходы по аренде',
     LI, AM, TBT, 'P&L Impact','Влияние на ОПУ','IFRS 16.53(b)','Note 6','-','',
     'Cross-ref: IS50200 finance costs','= часть IS50200'),
    ('LR50300','Short-term lease expense (exemption)','Расход по краткосрочной аренде (освобождение)',
     LI, AM, TBT, 'P&L Impact','Влияние на ОПУ','IFRS 16.6; IFRS 16.53(c)','Note 6','-','','',''),
    ('LR50400','Low-value asset lease expense (exemption)','Расход по аренде малоценных активов',
     LI, AM, TBT, 'P&L Impact','Влияние на ОПУ','IFRS 16.5(b); IFRS 16.53(d)','Note 6','-','','',''),
    ('LR50500','Variable lease payments not in measurement','Переменные платежи (вне расчёта обязательства)',
     LI, AM, TBT, 'P&L Impact','Влияние на ОПУ','IFRS 16.53(e)','Note 6','-','','',''),
    ('LR50600','Total IFRS 16 impact on P&L','Итого влияние МСФО 16 на ОПУ',
     ST, CA, CALC, 'P&L Impact','Влияние на ОПУ','IFRS 16.53','Note 6','','',
     'LR50100+LR50200+LR50300+LR50400+LR50500','',''),
]

LEASES_LIAB_ROWS = [
    ('',  'LEASE LIABILITIES — IFRS 16', 'ОБЯЗАТЕЛЬСТВА ПО АРЕНДЕ — МСФО (IFRS) 16',
     H, NA_SRC, NA_SRC, '', '', 'IFRS 16', 'Note 6', '', '', '', ''),
    ('',  'LEASE LIABILITY ROLLFORWARD', 'ДВИЖЕНИЕ ОБЯЗАТЕЛЬСТВ ПО АРЕНДЕ',
     SH, NA_SRC, NA_SRC, 'Rollforward', 'Движение', 'IFRS 16.43', '', '', '', '', ''),
    ('LL10100','Lease liabilities — opening balance','Обязательства по аренде — начало периода',
     RO, AM, TB, 'Rollforward','Движение','IFRS 16.43','Note 6','-','','',''),
    ('LL10200','New leases recognised','Новые договоры аренды',
     RM, AM, JD, 'Rollforward','Движение','IFRS 16.26','Note 6','-','',
     'PV of lease payments on lease commencement','ПС платежей по аренде на дату начала'),
    ('LL10300','Lease modifications (remeasurements)','Модификации аренды (пересчёт)',
     RM, AM, JD, 'Rollforward','Движение','IFRS 16.44; IFRS 16.45','Note 6','+/-','','',''),
    ('LL10400','Interest accrual (unwinding of discount)','Начисление процентов (раскрытие дисконта)',
     RM, AM, TBT, 'Rollforward','Движение','IFRS 16.43(b)','Note 6','-','',
     'Cross-ref: IS50200 / LR50200','= LR50200'),
    ('LL10500','Principal repayments','Погашение основного долга',
     RM, AM, JD, 'Rollforward','Движение','IFRS 16.43(c)','Note 6','+','',
     'Cross-ref: CF30500 (cash flow)','= CF30500'),
    ('LL10600','Early termination / lease disposals','Досрочное расторжение',
     RM, AM, JD, 'Rollforward','Движение','IFRS 16.46','Note 6','+','','',''),
    ('LL10700','FX translation adjustment','Курсовые разницы',
     RM, CA, JD, 'Rollforward','Движение','IAS 21.39','Note 6','+/-','','',''),
    ('LL10800','Lease liabilities — closing balance','Обязательства по аренде — конец периода',
     RC, CA, CALC, 'Rollforward','Движение','IFRS 16.47(b)','Note 6','-','',
     'LL10100+LL10200±LL10300+LL10400-LL10500+LL10600±LL10700  →  = BS50200+BS60600','= BS50200 + BS60600'),
    # Maturity analysis
    ('',  'MATURITY ANALYSIS OF UNDISCOUNTED LEASE PAYMENTS',
     'АНАЛИЗ СРОКОВ ПОГАШЕНИЯ БУДУЩИХ ПЛАТЕЖЕЙ ПО АРЕНДЕ (НЕДИСКОНТИРОВАННЫЕ)',
     SH, NA_SRC, NA_SRC, 'Maturity', 'Сроки', 'IFRS 16.58', '', '', '', '', ''),
    ('LL20100','Within 1 year','До 1 года',
     DI, NA_SRC, EXT, 'Maturity','Сроки','IFRS 16.58','Note 6','','','From lease schedules','Из графиков аренды'),
    ('LL20200','1–2 years','1–2 года',
     DI, NA_SRC, EXT, 'Maturity','Сроки','IFRS 16.58','Note 6','','','',''),
    ('LL20300','2–3 years','2–3 года',
     DI, NA_SRC, EXT, 'Maturity','Сроки','IFRS 16.58','Note 6','','','',''),
    ('LL20400','3–4 years','3–4 года',
     DI, NA_SRC, EXT, 'Maturity','Сроки','IFRS 16.58','Note 6','','','',''),
    ('LL20500','4–5 years','4–5 лет',
     DI, NA_SRC, EXT, 'Maturity','Сроки','IFRS 16.58','Note 6','','','',''),
    ('LL20600','More than 5 years','Более 5 лет',
     DI, NA_SRC, EXT, 'Maturity','Сроки','IFRS 16.58','Note 6','','','',''),
    ('LL20700','Total undiscounted lease payments','Итого (недисконтированные)',
     ST, CA, CALC, 'Maturity','Сроки','IFRS 16.58','Note 6','','',
     'LL20100+...+LL20600','',''),
    ('LL20800','Less: future finance charges','Минус: будущие финансовые расходы',
     LI, CA, CALC, 'Maturity','Сроки','IFRS 16.58','Note 6','-','','',''),
    ('LL20900','Present value = lease liabilities','Приведённая стоимость = обязательства по аренде',
     TO, CS, CALC, 'Maturity','Сроки','IFRS 16.58','Note 6','','',
     'LL20700 - LL20800  →  = LL10800','= LL10800'),
]

PROVISIONS_ROWS = [
    ('',  'PROVISIONS — IAS 37', 'РЕЗЕРВЫ — МСФО (IAS) 37',
     H, NA_SRC, NA_SRC, '', '', 'IAS 37', 'Note 17', '', '', '', ''),
    ('',  'PROVISIONS ROLLFORWARD BY CATEGORY', 'ДВИЖЕНИЕ РЕЗЕРВОВ ПО КАТЕГОРИЯМ',
     SH, NA_SRC, NA_SRC, 'Rollforward', 'Движение', 'IAS 37.84', '', '', '', '', ''),
    ('PR10100','Opening balance','Остаток на начало периода',
     RO, AM, TB, 'Provisions','Резервы','IAS 37.84(a)','Note 17','-','','',''),
    ('PR10200','Provisions recognised during the period','Резервы, признанные в периоде',
     RM, AM, TBT, 'Provisions','Резервы','IAS 37.84(b)','Note 17','-','',
     'Cross-ref: operating expenses in IS','Операционные расходы в ОПУ'),
    ('PR10300','Provisions used (cash outflows)','Использованные резервы (денежные выплаты)',
     RM, AM, JD, 'Provisions','Резервы','IAS 37.84(c)','Note 17','+','',
     'Cross-ref: CF (working capital changes)','Ссылка: CF оборотный капитал'),
    ('PR10400','Provisions reversed (unused)','Неиспользованные суммы, восстановленные',
     RM, AM, TBT, 'Provisions','Резервы','IAS 37.84(d)','Note 17','+','','',''),
    ('PR10500','Unwinding of discount (interest)','Раскрытие дисконта (начисление процентов)',
     RM, AM, TBT, 'Provisions','Резервы','IAS 37.60; IAS 37.84','Note 17','-','',
     'Finance cost for long-term provisions discounted to PV','Фин. расходы по долгоср. резервам, дисконтированным до ПС'),
    ('PR10600','FX translation differences','Курсовые разницы',
     RM, CA, JD, 'Provisions','Резервы','IAS 21','Note 17','+/-','','',''),
    ('PR10700','Closing balance','Остаток на конец периода',
     RC, CA, CALC, 'Provisions','Резервы','IAS 37.84(a)','Note 17','-','',
     'PR10100+PR10200-PR10300-PR10400+PR10500±PR10600  →  = BS50500+BS60700',
     '= BS50500 + BS60700'),
    # By category
    ('',  'BREAKDOWN BY PROVISION CATEGORY', 'РАЗБИВКА ПО ВИДАМ РЕЗЕРВОВ',
     SH, NA_SRC, NA_SRC, 'Categories', 'Категории', 'IAS 37.84', '', '', '', '', ''),
    ('PR20100','Legal and regulatory claims','Судебные и регуляторные претензии',
     DI, AM, TB, 'Categories','Категории','IAS 37.86','Note 17','','','',''),
    ('PR20200','Warranty provisions','Гарантийные резервы',
     DI, AM, TB, 'Categories','Категории','IAS 37.86','Note 17','','','',''),
    ('PR20300','Restructuring provisions','Резервы под реструктуризацию',
     DI, AM, TB, 'Categories','Категории','IAS 37.86; IAS 37.72','Note 17','','','',''),
    ('PR20400','Environmental and decommissioning','Экологические / ликвидационные резервы',
     DI, AM, TB, 'Categories','Категории','IAS 37.86','Note 17','','','',''),
    ('PR20500','Onerous contracts','Обременительные договоры',
     DI, AM, TB, 'Categories','Категории','IAS 37.66; IAS 37.86','Note 17','','','',''),
    ('PR20600','Other provisions','Прочие резервы',
     DI, AM, TB, 'Categories','Категории','IAS 37.86','Note 17','','','',''),
    ('PR20700','TOTAL PROVISIONS','ИТОГО РЕЗЕРВЫ',
     TO, CS, CALC, 'Categories','Категории','IAS 37.84','Note 17','','',
     'PR20100+...+PR20600  →  = PR10700','= PR10700 = BS50500+BS60700'),
]

DEFERRED_TAX_ROWS = [
    ('',  'DEFERRED TAX — IAS 12', 'ОТЛОЖЕННЫЙ НАЛОГ — МСФО (IAS) 12',
     H, NA_SRC, NA_SRC, '', '', 'IAS 12', 'Note 18', '', '', '', ''),
    ('',  'DEFERRED TAX MOVEMENT', 'ДВИЖЕНИЕ ОТЛОЖЕННОГО НАЛОГА',
     SH, NA_SRC, NA_SRC, 'Movement', 'Движение', 'IAS 12.81(g)', '', '', '', '', ''),
    ('DT10100','Net deferred tax — opening','Чистый отложенный налог — начало',
     RO, AM, TB, 'Movement','Движение','IAS 12.81(g)','Note 18','+/-','',
     'DTA net of DTL (or presented gross per IAS 12.74)',
     'ОНА за вычетом ОНО (или валово по МСФО 12.74)'),
    ('DT10200','Recognised in profit or loss','Признан в прибыли или убытке',
     RM, AM, TBT, 'Movement','Движение','IAS 12.81(g)(i)','Note 18','+/-','',
     'Cross-ref: IS70100 deferred tax component','Ссылка: компонент отл. налога в IS70100'),
    ('DT10300','Recognised in OCI','Признан в ПСД',
     RM, AM, TBT, 'Movement','Движение','IAS 12.81(g)(ii); IAS 12.61A','Note 18','+/-','',
     'Deferred tax on OCI items (revaluation, hedges, DBO remeasurement)',
     'Отл. налог по статьям ПСД (переоценка, хеджирование, ОПВ)'),
    ('DT10400','Recognised directly in equity','Признан непосредственно в капитале',
     RM, AM, JD, 'Movement','Движение','IAS 12.81(g)(ii)','Note 18','+/-','','',''),
    ('DT10500','Business combinations','Объединения бизнеса',
     RM, AM, JD, 'Movement','Движение','IFRS 3; IAS 12.81(g)','Note 18','+/-','','',''),
    ('DT10600','FX translation','Курсовые разницы',
     RM, CA, JD, 'Movement','Движение','IAS 21','Note 18','+/-','','',''),
    ('DT10700','Net deferred tax — closing','Чистый отложенный налог — конец',
     RC, CA, CALC, 'Movement','Движение','IAS 12.81(g)','Note 18','+/-','',
     'DT10100±DT10200±DT10300±DT10400±DT10500±DT10600  →  = BS20900 - BS50300',
     '= BS20900 (DTA) - BS50300 (DTL)'),
    # Breakdown by temporary difference
    ('',  'BREAKDOWN BY TEMPORARY DIFFERENCE', 'РАЗБИВКА ПО ВИДАМ ВРЕМЕННЫХ РАЗНИЦ',
     SH, NA_SRC, NA_SRC, 'Breakdown', 'Разбивка', 'IAS 12.81(g)', '', '', '', '', ''),
    ('DT20100','PP&E and intangibles (accelerated depreciation)','ОС и НМА (ускоренная амортизация)',
     DI, NA_SRC, TB, 'Breakdown','Разбивка','IAS 12.81(g)','Note 18','+/-','','Taxable temp. difference','Налогооблагаемая врем. разница'),
    ('DT20200','Lease ROU assets / lease liabilities','ППА / обязательства по аренде',
     DI, NA_SRC, TB, 'Breakdown','Разбивка','IAS 12; IFRS 16','Note 18','+/-','','',''),
    ('DT20300','Provisions (deductible when paid)','Резервы (вычит. при выплате)',
     DI, NA_SRC, TB, 'Breakdown','Разбивка','IAS 12.81(g)','Note 18','+','','Deductible temp. difference','Вычитаемая врем. разница'),
    ('DT20400','Employee benefit obligations','Обязательства по вознаграждениям работников',
     DI, NA_SRC, TB, 'Breakdown','Разбивка','IAS 12.81(g); IAS 19','Note 18','+','','',''),
    ('DT20500','Unrealised losses on financial assets','Нереализованные убытки по фин. активам',
     DI, NA_SRC, TB, 'Breakdown','Разбивка','IAS 12.81(g); IFRS 9','Note 18','+','','',''),
    ('DT20600','Tax losses carried forward','Перенесённые налоговые убытки',
     DI, NA_SRC, TB, 'Breakdown','Разбивка','IAS 12.81(e); IAS 12.37','Note 18','+','',
     'Recognised only if probable future taxable profit','Признаётся только при вероятной будущей прибыли'),
    ('DT20700','Other temporary differences','Прочие временные разницы',
     DI, NA_SRC, TB, 'Breakdown','Разбивка','IAS 12.81(g)','Note 18','+/-','','',''),
    ('DT20800','NET DEFERRED TAX ASSET/(LIABILITY)','ЧИСТЫЙ ОНА / (ОНО)',
     TO, CS, CALC, 'Breakdown','Разбивка','IAS 12.74; IAS 12.81(g)','Note 18','+/-','',
     'DT20100+...+DT20700  →  = BS20900 - BS50300','= BS20900 - BS50300'),
    # Current tax reconciliation
    ('',  'TAX RATE RECONCILIATION (IAS 12.81(c))', 'СВЕРКА НАЛОГОВОЙ СТАВКИ (МСФО 12.81(c))',
     SH, NA_SRC, NA_SRC, 'Rate Recon.', 'Сверка ставки', 'IAS 12.81(c)', '', '', '', '', ''),
    ('DT30100','Profit before tax','Прибыль до налогообложения',
     LI, CS, XRF, 'Rate Recon.','Сверка ставки','IAS 12.81(c)(i)','Note 18','+','',
     '= IS60000','= IS60000'),
    ('DT30200','Tax at statutory rate','Налог по законодательной ставке',
     LI, CA, CALC, 'Rate Recon.','Сверка ставки','IAS 12.81(c)(i)','Note 18','-','',
     'IS60000 × statutory tax rate','IS60000 × законодательная ставка'),
    ('DT30300','Effect of different tax rates in subsidiaries','Эффект разных ставок в дочерних компаниях',
     LI, NA_SRC, EXT, 'Rate Recon.','Сверка ставки','IAS 12.81(c)(iv)','Note 18','+/-','','',''),
    ('DT30400','Non-deductible expenses / non-taxable income','Невычитаемые расходы / необлагаемые доходы',
     LI, AM, JD, 'Rate Recon.','Сверка ставки','IAS 12.81(c)(v)','Note 18','+/-','','',''),
    ('DT30500','DTA recognised / (derecognised) on tax losses','ОНА по налоговым убыткам (признан. / списан.)',
     LI, AM, JD, 'Rate Recon.','Сверка ставки','IAS 12.81(c)','Note 18','+/-','','',''),
    ('DT30600','Other adjustments','Прочие корректировки',
     LI, AM, JD, 'Rate Recon.','Сверка ставки','IAS 12.81(c)','Note 18','+/-','','',''),
    ('DT30700','TOTAL INCOME TAX EXPENSE','ИТОГО РАСХОД ПО НАЛОГУ НА ПРИБЫЛЬ',
     TO, CS, CALC, 'Rate Recon.','Сверка ставки','IAS 12.81(c)','Note 18','-','',
     'DT30200+DT30300+DT30400+DT30500+DT30600  →  = IS70100','= IS70100'),
]

DBO_ROWS = [
    ('',  'DEFINED BENEFIT OBLIGATIONS — IAS 19', 'ОБЯЗАТЕЛЬСТВА ПО ПЕНСИОННЫМ ПЛАНАМ С УСТ. ВЫПЛАТАМИ — МСФО (IAS) 19',
     H, NA_SRC, NA_SRC, '', '', 'IAS 19', 'Note 19', '', '', '', ''),
    ('',  'DEFINED BENEFIT OBLIGATION (DBO) MOVEMENT', 'ДВИЖЕНИЕ ОБЯЗАТЕЛЬСТВА ПО ПЛАНАМ С УСТ. ВЫПЛАТАМИ',
     SH, NA_SRC, NA_SRC, 'DBO', 'ОПВ', 'IAS 19.140(a)', '', '', '', '', ''),
    ('DB10100','DBO — opening balance','ОПВ — начало периода',
     RO, AM, TB, 'DBO','ОПВ','IAS 19.140(a)','Note 19','-','','',''),
    ('DB10200','Current service cost','Стоимость услуг текущего периода',
     RM, AM, TBT, 'DBO','ОПВ','IAS 19.141(a); IAS 19.120(a)','Note 19','-','',
     'Cross-ref: IS admin/employee expenses','Ссылка: IS административные расходы'),
    ('DB10300','Past service cost / (credit)','Стоимость услуг прошлых периодов',
     RM, AM, TBT, 'DBO','ОПВ','IAS 19.141(b)','Note 19','+/-','','',''),
    ('DB10400','Interest cost (unwinding of discount)','Расходы на проценты (раскрытие дисконта)',
     RM, AM, TBT, 'DBO','ОПВ','IAS 19.141(c); IAS 19.123(b)','Note 19','-','',
     'Cross-ref: IS50200 finance costs','= часть IS50200'),
    ('DB10500','Remeasurement: actuarial losses/(gains)','Переоценка: актуарные убытки/(прибыли)',
     RM, AM, TBT, 'DBO','ОПВ','IAS 19.141(d); IAS 19.128','Note 19','+/-','',
     'Cross-ref: OCI10200 (in OCI, not P&L)','= OCI10200'),
    ('DB10600','Benefits paid','Выплаченные пенсионные пособия',
     RM, AM, JD, 'DBO','ОПВ','IAS 19.141(e)','Note 19','+','','Cash outflows to beneficiaries','Денежные выплаты получателям'),
    ('DB10700','Contributions by employees','Взносы работников',
     RM, AM, JD, 'DBO','ОПВ','IAS 19.141(f)','Note 19','+','','',''),
    ('DB10800','FX translation','Курсовые разницы',
     RM, CA, JD, 'DBO','ОПВ','IAS 21','Note 19','+/-','','',''),
    ('DB10900','DBO — closing balance','ОПВ — конец периода',
     RC, CA, CALC, 'DBO','ОПВ','IAS 19.140(a)','Note 19','-','',
     'DB10100+DB10200±DB10300+DB10400±DB10500-DB10600+DB10700±DB10800',''),
    # Plan assets
    ('',  'PLAN ASSETS MOVEMENT', 'ДВИЖЕНИЕ АКТИВОВ ПЛАНА',
     SH, NA_SRC, NA_SRC, 'Plan Assets', 'Активы плана', 'IAS 19.140(b)', '', '', '', '', ''),
    ('DB20100','Plan assets — opening fair value','Активы плана — начало (справедливая стоимость)',
     RO, AM, TB, 'Plan Assets','Активы плана','IAS 19.140(b)','Note 19','+','','',''),
    ('DB20200','Interest income on plan assets','Ожидаемый доход на активы плана',
     RM, AM, TBT, 'Plan Assets','Активы плана','IAS 19.141(c)','Note 19','+','',
     'Cross-ref: IS50100 finance income','= часть IS50100'),
    ('DB20300','Remeasurement: return above interest','Переоценка: доход сверх процентного',
     RM, AM, TBT, 'Plan Assets','Активы плана','IAS 19.141(d)','Note 19','+/-','',
     'Cross-ref: OCI10200','= часть OCI10200'),
    ('DB20400','Employer contributions','Взносы работодателя',
     RM, AM, JD, 'Plan Assets','Активы плана','IAS 19.141(e)','Note 19','+','','',''),
    ('DB20500','Benefits paid from plan assets','Выплаты из активов плана',
     RM, AM, JD, 'Plan Assets','Активы плана','IAS 19.141(e)','Note 19','-','','',''),
    ('DB20600','Plan assets — closing fair value','Активы плана — конец (справедливая стоимость)',
     RC, CA, CALC, 'Plan Assets','Активы плана','IAS 19.140(b)','Note 19','+','',
     'DB20100+DB20200±DB20300+DB20400-DB20500',''),
    # Net liability
    ('DB30100','NET DEFINED BENEFIT LIABILITY','ЧИСТОЕ ОБЯЗАТЕЛЬСТВО ПО ПЛАНАМ С УСТАНОВЛ. ВЫПЛАТАМИ',
     TO, CS, CALC, 'Net Liability','Чистое обязательство','IAS 19.63','Note 19','-','',
     'DB10900 - DB20600  →  = BS50400 (if net liability)',
     '= BS50400 (если чистое обязательство)'),
]

IP_ROWS = [
    ('',  'INVESTMENT PROPERTY — IAS 40', 'ИНВЕСТИЦИОННАЯ НЕДВИЖИМОСТЬ — МСФО (IAS) 40',
     H, NA_SRC, NA_SRC, '', '', 'IAS 40', 'Note 7', '', '', '', ''),
    *ppe_rollforward('IP', 'IP', 'INVESTMENT PROPERTY / ИНВЕСТИЦИОННАЯ НЕДВИЖИМОСТЬ'),
    ('',  'ADDITIONAL DISCLOSURES (IAS 40)', 'ДОПОЛНИТЕЛЬНЫЕ РАСКРЫТИЯ (МСФО 40)',
     SH, NA_SRC, NA_SRC, 'Disclosures', 'Раскрытия', 'IAS 40.75', '', '', '', '', ''),
    ('IP40100','Fair value at reporting date (if cost model)','Справедливая стоимость на отч. дату (если модель затрат)',
     NA, NA_SRC, EXT, 'Disclosures','Раскрытия','IAS 40.79(e)','Note 7','','','From independent valuer','От независимого оценщика'),
    ('IP40200','Rental income from investment property','Доход от аренды инвест. недвижимости',
     LI, AM, TBT, 'Disclosures','Раскрытия','IAS 40.75(f)','Note 7','+','',
     'Cross-ref: IS10100 / IS10200','= часть IS10100 или IS10200'),
    ('IP40300','Direct operating expenses (with rental income)','Прямые операционные расходы (приносящая доход)',
     LI, AM, TBT, 'Disclosures','Раскрытия','IAS 40.75(f)(ii)','Note 7','-','','',''),
    ('IP40400','Direct operating expenses (without rental income)','Прямые операционные расходы (не приносящая доход)',
     LI, AM, TBT, 'Disclosures','Раскрытия','IAS 40.75(f)(ii)','Note 7','-','','',''),
    ('IP40500','Capital commitments for investment property','Кап. обязательства по инвест. недвижимости',
     NA, NA_SRC, EXT, 'Disclosures','Раскрытия','IAS 40.75(h)','Note 7','','','',''),
]


# ══════════════════════════════════════════════════════════════════════════════
# 06  DISCLOSURES  (multi-sheet workbook)
# ══════════════════════════════════════════════════════════════════════════════

RECV_ROWS = [
    ('',  'TRADE AND OTHER RECEIVABLES — IFRS 9 / IFRS 7 / IAS 1',
     'ДЕБИТОРСКАЯ ЗАДОЛЖЕННОСТЬ — МСФО (IFRS) 9 / 7 / МСФО (IAS) 1',
     H, NA_SRC, NA_SRC, '', '', 'IFRS 9; IFRS 7; IAS 1', 'Note 8', '', '', '', ''),
    ('',  'BREAKDOWN OF RECEIVABLES', 'СОСТАВ ДЕБИТОРСКОЙ ЗАДОЛЖЕННОСТИ',
     SH, NA_SRC, NA_SRC, 'Breakdown', 'Состав', 'IAS 1.54(h)', '', '', '', '', ''),
    ('RV10100','Gross trade receivables','Валовая торговая дебиторская задолженность',
     LI, AM, TB, 'Breakdown','Состав','IFRS 9; IAS 1','Note 8','+','','',''),
    ('RV10200','Less: ECL allowance (bad debt provision)','Минус: резерв под ОКУ (резерв по сомнит. долгам)',
     LI, AM, TB, 'Breakdown','Состав','IFRS 9.5.5; IFRS 7.35H','Note 8','-','',
     'Expected credit loss allowance (IFRS 9 Stage 1/2/3)',
     'Резерв под ОКУ (МСФО 9, Стадии 1/2/3)'),
    ('RV10300','NET TRADE RECEIVABLES','ЧИСТАЯ ТОРГОВАЯ ДЕБИТОРСКАЯ ЗАДОЛЖЕННОСТЬ',
     ST, CS, CALC, 'Breakdown','Состав','IAS 1.54(h)','Note 8','+','',
     'RV10100 - RV10200  →  = BS10200','= BS10200'),
    ('RV10400','Other receivables (VAT, advances, other)','Прочая дебиторка (НДС, авансы, прочее)',
     LI, AM, TB, 'Breakdown','Состав','IAS 1.54(h)','Note 8','+','','',''),
    ('RV10500','TOTAL RECEIVABLES (Net)','ИТОГО ДЕБИТОРСКАЯ ЗАДОЛЖЕННОСТЬ (нетто)',
     TO, CS, CALC, 'Breakdown','Состав','','Note 8','+','',
     'RV10300 + RV10400  →  = BS10200 + BS10300','= BS10200 + BS10300'),
    # Aging
    ('',  'AGING ANALYSIS OF GROSS TRADE RECEIVABLES', 'АНАЛИЗ ДЕБИТОРКИ ПО СРОКАМ ВОЗНИКНОВЕНИЯ (ВАЛОВАЯ)',
     SH, NA_SRC, NA_SRC, 'Aging', 'Возраст долга', 'IFRS 7.35H; IFRS 7.36(c)', '', '', '', '', ''),
    ('RV20100','Not past due (current)','Не просроченная (текущая)',
     DI, NA_SRC, SAR, 'Aging','Возраст долга','IFRS 7.35H','Note 8','+','','From AR sub-ledger','Из суб-леджера дебиторки'),
    ('RV20200','Past due 1–30 days','Просрочка 1–30 дней',
     DI, NA_SRC, SAR, 'Aging','Возраст долга','IFRS 7.35H','Note 8','+','','',''),
    ('RV20300','Past due 31–60 days','Просрочка 31–60 дней',
     DI, NA_SRC, SAR, 'Aging','Возраст долга','IFRS 7.35H','Note 8','+','','',''),
    ('RV20400','Past due 61–90 days','Просрочка 61–90 дней',
     DI, NA_SRC, SAR, 'Aging','Возраст долга','IFRS 7.35H','Note 8','+','','',''),
    ('RV20500','Past due 91–180 days','Просрочка 91–180 дней',
     DI, NA_SRC, SAR, 'Aging','Возраст долга','IFRS 7.35H','Note 8','+','','',''),
    ('RV20600','Past due more than 180 days (credit-impaired)','Просрочка более 180 дней (обесцененная)',
     DI, NA_SRC, SAR, 'Aging','Возраст долга','IFRS 7.35H; IFRS 9.A (Stage 3)','Note 8','+','','',''),
    ('RV20700','TOTAL GROSS TRADE RECEIVABLES','ИТОГО ВАЛОВАЯ ДЕБИТОРКА',
     ST, CA, CALC, 'Aging','Возраст долга','IFRS 7.35H','Note 8','+','',
     'RV20100+...+RV20600  →  = RV10100','= RV10100'),
    # ECL movement
    ('',  'ECL ALLOWANCE MOVEMENT (IFRS 9)', 'ДВИЖЕНИЕ РЕЗЕРВА ПОД ОКУ (МСФО 9)',
     SH, NA_SRC, NA_SRC, 'ECL Movement', 'Движение ОКУ', 'IFRS 7.35H', '', '', '', '', ''),
    ('RV30100','ECL allowance — opening balance','Резерв ОКУ — начало периода',
     RO, AM, TB, 'ECL Movement','Движение ОКУ','IFRS 7.35H','Note 8','-','','',''),
    ('RV30200','New provisions / (reversals) — Stage 1/2','Новые начисления / (восстановления) — Стадии 1/2',
     RM, AM, TBT, 'ECL Movement','Движение ОКУ','IFRS 9.5.5','Note 8','+/-','',
     'Cross-ref: IS30400 ECL charge','= IS30400 (частично)'),
    ('RV30300','Provisions for credit-impaired (Stage 3)','Начисления по обесцененным (Стадия 3)',
     RM, AM, TBT, 'ECL Movement','Движение ОКУ','IFRS 9.5.5','Note 8','-','','',''),
    ('RV30400','Write-offs during the period','Списания в периоде',
     RM, AM, JD, 'ECL Movement','Движение ОКУ','IFRS 9.5.4.4','Note 8','+','','',''),
    ('RV30500','Recoveries of amounts previously written off','Возврат ранее списанных сумм',
     RM, AM, JD, 'ECL Movement','Движение ОКУ','IFRS 9','Note 8','+','','',''),
    ('RV30600','FX translation','Курсовые разницы',
     RM, CA, JD, 'ECL Movement','Движение ОКУ','IAS 21','Note 8','+/-','','',''),
    ('RV30700','ECL allowance — closing balance','Резерв ОКУ — конец периода',
     RC, CA, CALC, 'ECL Movement','Движение ОКУ','IFRS 7.35H','Note 8','-','',
     'RV30100±RV30200+RV30300-RV30400+RV30500±RV30600  →  = RV10200','= RV10200'),
]

PAYAB_ROWS = [
    ('',  'TRADE AND OTHER PAYABLES — IAS 1 / IFRS 7',
     'КРЕДИТОРСКАЯ ЗАДОЛЖЕННОСТЬ — МСФО (IAS) 1 / МСФО (IFRS) 7',
     H, NA_SRC, NA_SRC, '', '', 'IAS 1.54(k); IFRS 7', 'Note 13', '', '', '', ''),
    ('',  'BREAKDOWN OF PAYABLES', 'СОСТАВ КРЕДИТОРСКОЙ ЗАДОЛЖЕННОСТИ',
     SH, NA_SRC, NA_SRC, 'Breakdown', 'Состав', 'IAS 1.54(k)', '', '', '', '', ''),
    ('PY10100','Trade payables (suppliers)','Торговая кредиторская задолженность (поставщики)',
     LI, AM, TB, 'Breakdown','Состав','IAS 1.54(k); IFRS 9','Note 13','-','','',''),
    ('PY10200','Payables to related parties','Задолженность перед связанными сторонами',
     LI, AM, TB, 'Breakdown','Состав','IAS 1.54(k); IAS 24','Note 13; Note RP','-','',
     'Separately disclosed per IAS 24','Раздельно раскрывается по МСФО 24'),
    ('PY10300','Accrued liabilities (goods/services received not yet invoiced)','Начисленные обязательства',
     LI, AM, TB, 'Breakdown','Состав','IAS 1.54(k)','Note 13','-','','',''),
    ('PY10400','VAT payable','НДС к уплате',
     LI, AM, TB, 'Breakdown','Состав','IAS 1.54','Note 13','-','','',''),
    ('PY10500','Payroll taxes and social contributions payable','Налоги с зарплаты к уплате',
     LI, AM, TB, 'Breakdown','Состав','IAS 1.54','Note 13','-','','',''),
    ('PY10600','Dividends payable','Дивиденды к выплате',
     LI, AM, TB, 'Breakdown','Состав','IAS 1.54(k); IAS 32','Note 13','-','','',''),
    ('PY10700','Other payables and accruals','Прочие обязательства и начисления',
     LI, AM, TB, 'Breakdown','Состав','IAS 1.54','Note 13','-','','',''),
    ('PY10800','TOTAL TRADE AND OTHER PAYABLES','ИТОГО КРЕДИТОРСКАЯ ЗАДОЛЖЕННОСТЬ',
     TO, CS, CALC, 'Breakdown','Состав','IAS 1.54(k)','Note 13','-','',
     'PY10100+...+PY10700  →  = BS60100+BS60200+BS60300','= BS60100+BS60200+BS60300'),
    # Aging
    ('',  'AGING ANALYSIS (BY DUE DATE)', 'АНАЛИЗ ПО СРОКАМ ПОГАШЕНИЯ',
     SH, NA_SRC, NA_SRC, 'Aging', 'Возраст', 'IFRS 7.39(a)', '', '', '', '', ''),
    ('PY20100','Not yet due','Не наступил срок оплаты',
     DI, NA_SRC, SAP, 'Aging','Возраст','IFRS 7.39(a)','Note 13','-','','From AP sub-ledger','Из суб-леджера кредиторки'),
    ('PY20200','Past due 1–30 days','Просрочка 1–30 дней',
     DI, NA_SRC, SAP, 'Aging','Возраст','IFRS 7.39(a)','Note 13','-','','',''),
    ('PY20300','Past due 31–60 days','Просрочка 31–60 дней',
     DI, NA_SRC, SAP, 'Aging','Возраст','IFRS 7.39(a)','Note 13','-','','',''),
    ('PY20400','Past due more than 60 days','Просрочка более 60 дней',
     DI, NA_SRC, SAP, 'Aging','Возраст','IFRS 7.39(a)','Note 13','-','','',''),
    ('PY20500','TOTAL TRADE PAYABLES (aging check)','ИТОГО (проверка возраста)',
     TO, CA, CALC, 'Aging','Возраст','IFRS 7.39(a)','Note 13','-','',
     'PY20100+...+PY20400  →  = PY10100','= PY10100'),
    # Currency breakdown
    ('',  'CURRENCY BREAKDOWN OF PAYABLES', 'РАЗБИВКА КРЕДИТОРКИ ПО ВАЛЮТАМ',
     SH, NA_SRC, NA_SRC, 'Currency', 'Валюта', 'IFRS 7.34(a)', '', '', '', '', ''),
    ('PY30100','Functional currency (e.g. KZT / RUB / USD)','Функциональная валюта',
     DI, NA_SRC, SAP, 'Currency','Валюта','IFRS 7.34(a)','Note 13','-','','',''),
    ('PY30200','USD','Доллар США',
     DI, NA_SRC, SAP, 'Currency','Валюта','IFRS 7.34(a)','Note 13','-','','',''),
    ('PY30300','EUR','Евро',
     DI, NA_SRC, SAP, 'Currency','Валюта','IFRS 7.34(a)','Note 13','-','','',''),
    ('PY30400','Other currencies','Прочие валюты',
     DI, NA_SRC, SAP, 'Currency','Валюта','IFRS 7.34(a)','Note 13','-','','',''),
    ('PY30500','TOTAL','ИТОГО',
     TO, CA, CALC, 'Currency','Валюта','IFRS 7.34(a)','Note 13','-','',
     'PY30100+...+PY30400  →  = PY10100','= PY10100'),
]

INVENT_ROWS = [
    ('',  'INVENTORIES — IAS 2', 'ЗАПАСЫ — МСФО (IAS) 2',
     H, NA_SRC, NA_SRC, '', '', 'IAS 2', 'Note 10', '', '', '', ''),
    ('',  'BREAKDOWN BY CATEGORY', 'РАЗБИВКА ПО КАТЕГОРИЯМ',
     SH, NA_SRC, NA_SRC, 'Breakdown', 'Состав', 'IAS 2.36(b)', '', '', '', '', ''),
    ('IN10100','Raw materials and consumables','Сырьё и вспомогательные материалы',
     LI, AM, TB, 'Breakdown','Состав','IAS 2.36(b)','Note 10','+','','',''),
    ('IN10200','Work in progress','Незавершённое производство',
     LI, AM, TB, 'Breakdown','Состав','IAS 2.36(b)','Note 10','+','','',''),
    ('IN10300','Finished goods','Готовая продукция',
     LI, AM, TB, 'Breakdown','Состав','IAS 2.36(b)','Note 10','+','','',''),
    ('IN10400','Goods for resale (trading stock)','Товары для перепродажи',
     LI, AM, TB, 'Breakdown','Состав','IAS 2.36(b)','Note 10','+','','',''),
    ('IN10500','Spare parts and supplies','Запасные части и хозматериалы',
     LI, AM, TB, 'Breakdown','Состав','IAS 2.36(b)','Note 10','+','','',''),
    ('IN10600','Other inventories','Прочие запасы',
     LI, AM, TB, 'Breakdown','Состав','IAS 2.36(b)','Note 10','+','','',''),
    ('IN10700','Less: allowance for obsolescence (NRV write-down)','Минус: резерв под обесценение (до ЧРС)',
     LI, AM, TB, 'Breakdown','Состав','IAS 2.28; IAS 2.36(e)','Note 10','-','',
     'Write-down to net realisable value','Списание до чистой стоимости реализации'),
    ('IN10800','TOTAL INVENTORIES (Net)','ИТОГО ЗАПАСЫ (нетто)',
     TO, CS, CALC, 'Breakdown','Состав','IAS 2.36(b)','Note 10','+','',
     'IN10100+...+IN10600+IN10700  →  = BS10500','= BS10500'),
    # P&L disclosures
    ('',  'IAS 2 P&L DISCLOSURES', 'РАСКРЫТИЯ МСФО 2 В ОПУ',
     SH, NA_SRC, NA_SRC, 'P&L', 'ОПУ', 'IAS 2.36', '', '', '', '', ''),
    ('IN20100','Cost of inventories recognised as expense (COGS)','Себестоимость запасов в расходах (COGS)',
     LI, CS, XRF, 'P&L','ОПУ','IAS 2.36(d)','Note 10; Note 25','-','',
     '= IS20100','= IS20100'),
    ('IN20200','Amount of write-down to NRV (during period)','Сумма списания до ЧРС за период',
     LI, AM, TBT, 'P&L','ОПУ','IAS 2.36(e)','Note 10','-','','',''),
    ('IN20300','Reversal of previous write-downs','Восстановление предыдущих списаний',
     LI, AM, TBT, 'P&L','ОПУ','IAS 2.36(f)','Note 10','+','','',''),
    ('IN20400','Inventories pledged as collateral','Запасы, переданные в залог',
     NA, NA_SRC, EXT, 'P&L','ОПУ','IAS 2.36(g)','Note 10','','','From security register','Из реестра залогов'),
]

CASH_COMP_ROWS = [
    ('',  'CASH AND CASH EQUIVALENTS — IAS 7', 'ДЕНЕЖНЫЕ СРЕДСТВА И ЭКВИВАЛЕНТЫ — МСФО (IAS) 7',
     H, NA_SRC, NA_SRC, '', '', 'IAS 7.45; IAS 7.48', 'Note 20', '', '', '', ''),
    ('',  'COMPOSITION OF CASH AND CASH EQUIVALENTS', 'СОСТАВ ДЕНЕЖНЫХ СРЕДСТВ И ЭКВИВАЛЕНТОВ',
     SH, NA_SRC, NA_SRC, 'Composition', 'Состав', 'IAS 7.45; IAS 7.48', '', '', '', '', ''),
    ('CC10100','Cash on hand','Наличные денежные средства (касса)',
     LI, AM, TB, 'Composition','Состав','IAS 7.6','Note 20','+','','',''),
    ('CC10200','Bank current accounts','Расчётные счета в банках',
     LI, AM, TB, 'Composition','Состав','IAS 7.6','Note 20','+','','',''),
    ('CC10300','Short-term deposits (maturity ≤3 months)','Краткосрочные депозиты (срок ≤3 мес.)',
     LI, AM, TB, 'Composition','Состав','IAS 7.6','Note 20','+','',
     'Included in cash equivalents: original maturity ≤3 months',
     'Включаются в эквиваленты ДС: первоначальный срок ≤3 мес.'),
    ('CC10400','Money market funds','Фонды денежного рынка',
     LI, AM, TB, 'Composition','Состав','IAS 7.6','Note 20','+','','',''),
    ('CC10500','Restricted cash (excluded from cash equivalents)','Ограниченные ДС (исключены из эквивалентов)',
     LI, AM, TB, 'Composition','Состав','IAS 7.48','Note 20','','',
     'Disclosed separately; classified in other financial assets or other assets',
     'Раскрываются отдельно; классифицируются в прочих фин. активах'),
    ('CC10600','TOTAL CASH AND CASH EQUIVALENTS','ИТОГО ДЕНЕЖНЫЕ СРЕДСТВА И ЭКВИВАЛЕНТЫ',
     TO, CS, CALC, 'Composition','Состав','IAS 7.45','Note 20','+','',
     'CC10100+CC10200+CC10300+CC10400  →  = BS10100 = CF40300','= BS10100 = CF40300'),
    # Currency breakdown
    ('',  'CASH BY CURRENCY', 'ДС ПО ВАЛЮТАМ',
     SH, NA_SRC, NA_SRC, 'Currency', 'Валюта', 'IFRS 7.34(a)', '', '', '', '', ''),
    ('CC20100','Functional currency','Функциональная валюта',
     DI, NA_SRC, TB, 'Currency','Валюта','IFRS 7.34(a)','Note 20','+','','',''),
    ('CC20200','USD','Доллар США',
     DI, NA_SRC, TB, 'Currency','Валюта','IFRS 7.34(a)','Note 20','+','','',''),
    ('CC20300','EUR','Евро',
     DI, NA_SRC, TB, 'Currency','Валюта','IFRS 7.34(a)','Note 20','+','','',''),
    ('CC20400','Other currencies','Прочие валюты',
     DI, NA_SRC, TB, 'Currency','Валюта','IFRS 7.34(a)','Note 20','+','','',''),
    ('CC20500','TOTAL (currency check)','ИТОГО (проверка валют)',
     TO, CA, CALC, 'Currency','Валюта','IFRS 7.34(a)','Note 20','+','',
     'CC20100+...+CC20400  →  = CC10600','= CC10600'),
]


FIN_INST_ROWS = [
    ('',  'FINANCIAL INSTRUMENTS — IFRS 9 / IFRS 7 / IFRS 13',
     'ФИНАНСОВЫЕ ИНСТРУМЕНТЫ — МСФО (IFRS) 9 / 7 / 13',
     H, NA_SRC, NA_SRC, '', '', 'IFRS 9; IFRS 7; IFRS 13', 'Note 14; Note 15', '', '', '', ''),
    # Classification
    ('',  'CLASSIFICATION AND MEASUREMENT (IFRS 9)', 'КЛАССИФИКАЦИЯ И ОЦЕНКА (МСФО 9)',
     SH, NA_SRC, NA_SRC, 'Classification', 'Классификация', 'IFRS 9.4; IFRS 7.8', '', '', '', '', ''),
    ('FI10100','Financial assets at amortised cost','Фин. активы по амортизируемой стоимости',
     LI, AM, TB, 'Classification','Классификация','IFRS 9.4.1.2; IFRS 7.8(a)','Note 14','+','',
     'Business model: hold to collect. SPPI test passed.',
     'Бизнес-модель: удержание для получения. Тест SPPI пройден.'),
    ('FI10200','Financial assets at FVOCI (debt instruments)','Фин. активы по ССПСД (долговые инструменты)',
     LI, AM, TB, 'Classification','Классификация','IFRS 9.4.1.2A; IFRS 7.8(d)','Note 14','+','',
     'Business model: hold to collect and sell. SPPI test passed.',
     'Бизнес-модель: удержание и продажа. Тест SPPI пройден.'),
    ('FI10300','Financial assets at FVTPL (mandatory)','Фин. активы по ССПУ (обязательно)',
     LI, AM, TB, 'Classification','Классификация','IFRS 9.4.1.4; IFRS 7.8(a)','Note 14','+','',
     'Residual category; trading assets, derivatives.',
     'Остаточная категория; торговые активы, производные.'),
    ('FI10400','Equity investments at FVOCI (designated)','Долевые инвестиции по ССПСД (по выбору)',
     LI, AM, TB, 'Classification','Классификация','IFRS 9.4.1.4; IFRS 7.8','Note 14','+','','',''),
    ('FI10500','TOTAL FINANCIAL ASSETS','ИТОГО ФИНАНСОВЫЕ АКТИВЫ',
     ST, CA, CALC, 'Classification','Классификация','IFRS 7.8','Note 14','+','',
     'FI10100+FI10200+FI10300+FI10400  →  links to BS10700+BS20800+BS21000',''),
    ('FI10600','Financial liabilities at amortised cost','Фин. обязательства по амортизируемой стоимости',
     LI, AM, TB, 'Classification','Классификация','IFRS 9.4.2.1; IFRS 7.8(f)','Note 15','-','',
     'Borrowings, trade payables, lease liabilities — at amortised cost',
     'Займы, кредиторка, аренда — по амортизируемой стоимости'),
    ('FI10700','Financial liabilities at FVTPL (derivatives)','Фин. обязательства по ССПУ (производные)',
     LI, AM, TB, 'Classification','Классификация','IFRS 9.4.2.2; IFRS 7.8(e)','Note 15','-','','',''),
    ('FI10800','TOTAL FINANCIAL LIABILITIES','ИТОГО ФИНАНСОВЫЕ ОБЯЗАТЕЛЬСТВА',
     ST, CA, CALC, 'Classification','Классификация','IFRS 7.8','Note 15','-','',
     'FI10600+FI10700  →  links to BS50100+BS50200+BS50600+BS60500+BS60600+BS60100',''),
    # Fair value hierarchy
    ('',  'FAIR VALUE HIERARCHY (IFRS 13)', 'ИЕРАРХИЯ СПРАВЕДЛИВОЙ СТОИМОСТИ (МСФО 13)',
     SH, NA_SRC, NA_SRC, 'Fair Value', 'Справедл. стоимость', 'IFRS 13.93; IFRS 7.25', '', '', '', '', ''),
    ('FI20100','Level 1 — Quoted prices in active markets','Уровень 1 — Котируемые цены на активных рынках',
     DI, NA_SRC, EXT, 'Fair Value','Справедл. стоимость','IFRS 13.76; IFRS 13.93(b)','Note 14','+/-','',
     'Listed equity, government bonds — market price directly observable',
     'Акции в листинге, гос. облигации — цена непосредственно наблюдаема'),
    ('FI20200','Level 2 — Observable inputs (other than Level 1)','Уровень 2 — Наблюдаемые данные (не Уровень 1)',
     DI, NA_SRC, EXT, 'Fair Value','Справедл. стоимость','IFRS 13.81; IFRS 13.93(b)','Note 14','+/-','',
     'Interest rate swaps, FX forwards — market rates observable',
     'Процентные свопы, форварды — рыночные ставки наблюдаемы'),
    ('FI20300','Level 3 — Unobservable inputs (significant)','Уровень 3 — Ненаблюдаемые данные (существенные)',
     DI, NA_SRC, EXT, 'Fair Value','Справедл. стоимость','IFRS 13.86; IFRS 13.93(b)','Note 14','+/-','',
     'Unlisted equity, contingent consideration — DCF / comparable',
     'Некотируемые акции, условное возмещение — DCF / аналоги'),
    ('FI20400','TOTAL AT FAIR VALUE','ИТОГО ПО СПРАВЕДЛИВОЙ СТОИМОСТИ',
     ST, CA, CALC, 'Fair Value','Справедл. стоимость','IFRS 13.93','Note 14','+/-','',
     'FI20100+FI20200+FI20300',''),
    # Level 3 rollforward
    ('',  'LEVEL 3 FINANCIAL INSTRUMENTS — ROLLFORWARD', 'УРОВЕНЬ 3 — ДВИЖЕНИЕ',
     SH, NA_SRC, NA_SRC, 'L3 Rollforward', 'Движение Ур.3', 'IFRS 13.93(e)', '', '', '', '', ''),
    ('FI30100','Opening balance (Level 3)','Начало периода (Уровень 3)',
     RO, AM, TB, 'L3 Rollforward','Движение Ур.3','IFRS 13.93(e)','Note 14','+/-','','',''),
    ('FI30200','Gains/(losses) in profit or loss','Прибыли/(убытки) в ОПУ',
     RM, AM, TBT, 'L3 Rollforward','Движение Ур.3','IFRS 13.93(e)(i)','Note 14','+/-','','',''),
    ('FI30300','Gains/(losses) in OCI','Прибыли/(убытки) в ПСД',
     RM, AM, TBT, 'L3 Rollforward','Движение Ур.3','IFRS 13.93(e)(i)','Note 14','+/-','','',''),
    ('FI30400','Purchases, issuances, settlements','Покупки, выпуски, погашения',
     RM, AM, JD, 'L3 Rollforward','Движение Ур.3','IFRS 13.93(e)(iii)','Note 14','+/-','','',''),
    ('FI30500','Transfers into / out of Level 3','Переводы в/из Уровень 3',
     RM, AM, JD, 'L3 Rollforward','Движение Ур.3','IFRS 13.93(e)(iv)','Note 14','+/-','','',''),
    ('FI30600','Closing balance (Level 3)','Конец периода (Уровень 3)',
     RC, CA, CALC, 'L3 Rollforward','Движение Ур.3','IFRS 13.93(e)','Note 14','+/-','',
     'FI30100±FI30200±FI30300±FI30400±FI30500  →  = FI20300','= FI20300'),
]

CREDIT_RISK_ROWS = [
    ('',  'CREDIT RISK — IFRS 7', 'КРЕДИТНЫЙ РИСК — МСФО (IFRS) 7',
     H, NA_SRC, NA_SRC, '', '', 'IFRS 7.33–38; IFRS 7.35A–35N', 'Note 14', '', '', '', ''),
    ('',  'MAXIMUM EXPOSURE TO CREDIT RISK', 'МАКСИМАЛЬНАЯ ПОДВЕРЖЕННОСТЬ КРЕДИТНОМУ РИСКУ',
     SH, NA_SRC, NA_SRC, 'Exposure', 'Подверженность', 'IFRS 7.36(a)', '', '', '', '', ''),
    ('CR10100','Trade receivables (gross)','Торговая дебиторка (валовая)',
     LI, CS, SAR, 'Exposure','Подверженность','IFRS 7.36(a)','Note 14','+','','= RV10100','= RV10100'),
    ('CR10200','Loans receivable','Займы выданные',
     LI, AM, TB, 'Exposure','Подверженность','IFRS 7.36(a)','Note 14','+','','',''),
    ('CR10300','Cash and cash equivalents','Денежные средства',
     LI, CS, XRF, 'Exposure','Подверженность','IFRS 7.36(a)','Note 14','+','','= BS10100','= CC10600'),
    ('CR10400','Guarantees and other contingent credit exposures','Гарантии и прочие условные кредитные риски',
     LI, NA_SRC, EXT, 'Exposure','Подверженность','IFRS 7.36(b)','Note 14','','','Off-balance sheet','За балансом'),
    ('CR10500','TOTAL CREDIT EXPOSURE','ИТОГО КРЕДИТНАЯ ПОДВЕРЖЕННОСТЬ',
     ST, CA, CALC, 'Exposure','Подверженность','IFRS 7.36','Note 14','+','',
     'CR10100+CR10200+CR10300+CR10400',''),
    # ECL by stage
    ('',  'ECL STAGING ANALYSIS (IFRS 9.5.5)', 'АНАЛИЗ ПО СТАДИЯМ ОКУ (МСФО 9.5.5)',
     SH, NA_SRC, NA_SRC, 'ECL Staging', 'Стадии ОКУ', 'IFRS 9.5.5; IFRS 7.35H', '', '', '', '', ''),
    ('CR20100','Stage 1 — Performing (12-month ECL)','Стадия 1 — Выполнение (12-мес. ОКУ)',
     DI, NA_SRC, SAR, 'ECL Staging','Стадии ОКУ','IFRS 9.5.5.1','Note 14','+','',
     'No significant increase in credit risk since initial recognition',
     'Нет существенного увеличения кредитного риска'),
    ('CR20200','Stage 2 — Underperforming (lifetime ECL)','Стадия 2 — Ухудшение (пожизн. ОКУ)',
     DI, NA_SRC, SAR, 'ECL Staging','Стадии ОКУ','IFRS 9.5.5.3','Note 14','+','',
     'Significant increase in credit risk (not yet credit-impaired)',
     'Существенное увеличение кредитного риска (не обесценено)'),
    ('CR20300','Stage 3 — Credit-impaired (lifetime ECL)','Стадия 3 — Обесценено (пожизн. ОКУ)',
     DI, NA_SRC, SAR, 'ECL Staging','Стадии ОКУ','IFRS 9.5.5.3','Note 14','+','',
     'Credit-impaired: past due >90 days or other objective evidence',
     'Обесценено: просрочка >90 дней или иные объективные признаки'),
    ('CR20400','TOTAL GROSS EXPOSURE','ИТОГО ВАЛОВАЯ ПОДВЕРЖЕННОСТЬ',
     ST, CA, CALC, 'ECL Staging','Стадии ОКУ','IFRS 7.35H','Note 14','+','',
     'CR20100+CR20200+CR20300  →  = RV10100','= RV10100'),
    # Concentration
    ('',  'CREDIT CONCENTRATION', 'КОНЦЕНТРАЦИЯ КРЕДИТНОГО РИСКА',
     SH, NA_SRC, NA_SRC, 'Concentration', 'Концентрация', 'IFRS 7.34(a)', '', '', '', '', ''),
    ('CR30100','Top 5 customers (% of total receivables)','Топ-5 клиентов (% от общей дебиторки)',
     NA, NA_SRC, SAR, 'Concentration','Концентрация','IFRS 7.34(a)','Note 14','','','',''),
    ('CR30200','Collateral and credit enhancements held','Залоги и кредитное обеспечение',
     NA, NA_SRC, EXT, 'Concentration','Концентрация','IFRS 7.36(b)','Note 14','','','',''),
]

LIQ_RISK_ROWS = [
    ('',  'LIQUIDITY RISK — IFRS 7', 'РИСК ЛИКВИДНОСТИ — МСФО (IFRS) 7',
     H, NA_SRC, NA_SRC, '', '', 'IFRS 7.39; IFRS 7.B11', 'Note 15; Note 16', '', '', '', ''),
    ('',  'MATURITY ANALYSIS — FINANCIAL LIABILITIES (UNDISCOUNTED)', 'АНАЛИЗ СРОКОВ — ФИН. ОБЯЗАТЕЛЬСТВА (НЕДИСКОНТ.)',
     SH, NA_SRC, NA_SRC, 'Maturity', 'Сроки', 'IFRS 7.39(a)', '', '', '', '', ''),
    ('LQ10100','Borrowings (undiscounted cash flows)','Займы (недисконтированные денежные потоки)',
     DI, NA_SRC, EXT, 'Maturity','Сроки','IFRS 7.39(a)','Note 16','','','From loan repayment schedules','Из графиков погашения'),
    ('LQ10110','  — within 1 year','  — до 1 года',     DI, NA_SRC, EXT, 'Maturity','Сроки','IFRS 7.39','Note 16','','','',''),
    ('LQ10120','  — 1–2 years','  — 1–2 года',          DI, NA_SRC, EXT, 'Maturity','Сроки','IFRS 7.39','Note 16','','','',''),
    ('LQ10130','  — 2–5 years','  — 2–5 лет',           DI, NA_SRC, EXT, 'Maturity','Сроки','IFRS 7.39','Note 16','','','',''),
    ('LQ10140','  — over 5 years','  — свыше 5 лет',    DI, NA_SRC, EXT, 'Maturity','Сроки','IFRS 7.39','Note 16','','','',''),
    ('LQ10200','Lease liabilities (undiscounted)','Аренда (недисконтированные)',
     DI, NA_SRC, EXT, 'Maturity','Сроки','IFRS 7.39(a); IFRS 16.58','Note 6','','','= LL20700',''),
    ('LQ10300','Trade payables','Торговая кредиторка',
     DI, CS, SAP, 'Maturity','Сроки','IFRS 7.39(a)','Note 13','','','All within 1 year','Все в течение 1 года'),
    ('LQ10400','Derivative financial liabilities','Производные фин. обязательства',
     DI, NA_SRC, EXT, 'Maturity','Сроки','IFRS 7.39(a); IFRS 7.B11','Note 15','','','',''),
    ('LQ10500','TOTAL UNDISCOUNTED FINANCIAL LIABILITIES','ИТОГО НЕДИСКОНТ. ФИН. ОБЯЗАТЕЛЬСТВА',
     ST, CA, CALC, 'Maturity','Сроки','IFRS 7.39(a)','','','','LQ10100+LQ10200+LQ10300+LQ10400',''),
    # Interest rate sensitivity
    ('',  'INTEREST RATE RISK (IFRS 7.40–42)', 'ПРОЦЕНТНЫЙ РИСК (МСФО 7.40–42)',
     SH, NA_SRC, NA_SRC, 'Rate Risk', 'Процентный риск', 'IFRS 7.40', '', '', '', '', ''),
    ('LQ20100','Variable rate borrowings (carrying amount)','Займы с плавающей ставкой (балансовая стоимость)',
     LI, AM, TB, 'Rate Risk','Процентный риск','IFRS 7.40','Note 16','','','',''),
    ('LQ20200','Sensitivity: effect of +100 bps on profit','Чувствительность: +100 б.п. на прибыль',
     NA, NA_SRC, EXT, 'Rate Risk','Процентный риск','IFRS 7.40; IFRS 7.42','Note 16','','','',''),
    ('LQ20300','Sensitivity: effect of -100 bps on profit','Чувствительность: -100 б.п. на прибыль',
     NA, NA_SRC, EXT, 'Rate Risk','Процентный риск','IFRS 7.40; IFRS 7.42','Note 16','','','',''),
    # FX sensitivity
    ('',  'FOREIGN EXCHANGE RISK (IFRS 7.40–42)', 'ВАЛЮТНЫЙ РИСК (МСФО 7.40–42)',
     SH, NA_SRC, NA_SRC, 'FX Risk', 'Валютный риск', 'IFRS 7.40', '', '', '', '', ''),
    ('LQ30100','Net FX exposure (USD)','Чистая валютная позиция (USD)',
     LI, CA, JD, 'FX Risk','Валютный риск','IFRS 7.40','Note 15','','','',''),
    ('LQ30200','Net FX exposure (EUR)','Чистая валютная позиция (EUR)',
     LI, CA, JD, 'FX Risk','Валютный риск','IFRS 7.40','Note 15','','','',''),
    ('LQ30300','Sensitivity: +10% appreciation of USD on profit','Чувствительность: +10% укрепление USD на прибыль',
     NA, NA_SRC, EXT, 'FX Risk','Валютный риск','IFRS 7.40','Note 15','','','',''),
]

REVENUE_ROWS = [
    ('',  'REVENUE — IFRS 15', 'ВЫРУЧКА — МСФО (IFRS) 15',
     H, NA_SRC, NA_SRC, '', '', 'IFRS 15', 'Note 3', '', '', '', ''),
    # Disaggregation
    ('',  'DISAGGREGATION OF REVENUE (IFRS 15.114)', 'ДЕЗАГРЕГАЦИЯ ВЫРУЧКИ (МСФО 15.114)',
     SH, NA_SRC, NA_SRC, 'Disaggregation', 'Разбивка', 'IFRS 15.114; IFRS 15.B87', '', '', '', '', ''),
    ('RE10100','Revenue by product/service line: Product A','Выручка по продуктам/услугам: Продукт A',
     DI, AM, JD, 'Disaggregation','Разбивка','IFRS 15.114; IFRS 15.B89','Note 3','+','','',''),
    ('RE10200','Revenue by product/service line: Product B','Выручка по продуктам/услугам: Продукт B',
     DI, AM, JD, 'Disaggregation','Разбивка','IFRS 15.114; IFRS 15.B89','Note 3','+','','',''),
    ('RE10300','Revenue by product/service line: Services','Выручка по продуктам/услугам: Услуги',
     DI, AM, JD, 'Disaggregation','Разбивка','IFRS 15.114; IFRS 15.B89','Note 3','+','','',''),
    ('RE10400','Revenue by geography: Domestic','Выручка по географии: Внутренний рынок',
     DI, AM, JD, 'Disaggregation','Разбивка','IFRS 15.114; IFRS 15.B89','Note 3','+','','',''),
    ('RE10500','Revenue by geography: Export','Выручка по географии: Экспорт',
     DI, AM, JD, 'Disaggregation','Разбивка','IFRS 15.114; IFRS 15.B89','Note 3','+','','',''),
    ('RE10600','Revenue by timing: At a point in time','Выручка по времени: В момент времени',
     DI, AM, JD, 'Disaggregation','Разбивка','IFRS 15.114; IFRS 15.B89','Note 3','+','',
     'Performance obligation satisfied at point in time (IFRS 15.38)',
     'Обязанность к исполнению выполняется в момент времени'),
    ('RE10700','Revenue by timing: Over time','Выручка по времени: На протяжении времени',
     DI, AM, JD, 'Disaggregation','Разбивка','IFRS 15.114; IFRS 15.B89','Note 3','+','',
     'Performance obligation satisfied over time (IFRS 15.35)',
     'Обязанность выполняется на протяжении времени'),
    ('RE10800','TOTAL REVENUE (disaggregation check)','ИТОГО ВЫРУЧКА (проверка разбивки)',
     TO, CS, CALC, 'Disaggregation','Разбивка','IFRS 15.114','Note 3','+','',
     'Must equal IS10100','= IS10100'),
    # Contract assets/liabilities
    ('',  'CONTRACT ASSETS AND LIABILITIES', 'АКТИВЫ И ОБЯЗАТЕЛЬСТВА ПО ДОГОВОРАМ',
     SH, NA_SRC, NA_SRC, 'Contract Balances', 'Балансы по договорам', 'IFRS 15.116; IFRS 15.105', '', '', '', '', ''),
    ('RE20100','Contract assets (opening)','Активы по договорам (начало)',
     RO, AM, TB, 'Contract Balances','Балансы по договорам','IFRS 15.105; IFRS 15.116(a)','Note 3','+','',
     '= part of BS10400 (current) or BS21100 (non-current)',''),
    ('RE20200','Revenue recognised from opening contract liabilities','Выручка из открытых обязательств по договорам',
     RM, AM, JD, 'Contract Balances','Балансы по договорам','IFRS 15.116(b)','Note 3','+','','',''),
    ('RE20300','Invoiced in period (billed not yet recognised)','Выставлено в периоде (не признанная выручка)',
     RM, AM, JD, 'Contract Balances','Балансы по договорам','IFRS 15.116','Note 3','+/-','','',''),
    ('RE20400','Contract assets (closing)','Активы по договорам (конец)',
     RC, CS, CALC, 'Contract Balances','Балансы по договорам','IFRS 15.105','Note 3','+','',
     '→ = BS10400 (current portion) + BS21100 (NC portion)',''),
    ('RE20500','Contract liabilities (opening)','Обязательства по договорам (начало)',
     RO, AM, TB, 'Contract Balances','Балансы по договорам','IFRS 15.105; IFRS 15.116(a)','Note 3','-','',
     '= BS60800 prior period','= BS60800 предыдущего периода'),
    ('RE20600','Contract liabilities (closing)','Обязательства по договорам (конец)',
     RC, CS, CALC, 'Contract Balances','Балансы по договорам','IFRS 15.105','Note 3','-','',
     '→ = BS60800','= BS60800'),
    # Remaining performance obligations
    ('',  'REMAINING PERFORMANCE OBLIGATIONS (IFRS 15.120)', 'ОСТАВШИЕСЯ ОБЯЗАТЕЛЬСТВА К ИСПОЛНЕНИЮ',
     SH, NA_SRC, NA_SRC, 'RPO', 'Оставшиеся обяз.', 'IFRS 15.120', '', '', '', '', ''),
    ('RE30100','RPO to be recognised within 12 months','Признание в течение 12 месяцев',
     NA, NA_SRC, EXT, 'RPO','Оставшиеся обяз.','IFRS 15.120','Note 3','','','From contract register','Из реестра договоров'),
    ('RE30200','RPO to be recognised after 12 months','Признание после 12 месяцев',
     NA, NA_SRC, EXT, 'RPO','Оставшиеся обяз.','IFRS 15.120','Note 3','','','',''),
    ('RE30300','TOTAL REMAINING PERFORMANCE OBLIGATIONS','ИТОГО ОСТАВШИЕСЯ ОБЯЗАТЕЛЬСТВА',
     ST, CA, CALC, 'RPO','Оставшиеся обяз.','IFRS 15.120','Note 3','','','RE30100+RE30200',''),
]

RP_ROWS = [
    ('',  'RELATED PARTY DISCLOSURES — IAS 24', 'РАСКРЫТИЯ ПО СВЯЗАННЫМ СТОРОНАМ — МСФО (IAS) 24',
     H, NA_SRC, NA_SRC, '', '', 'IAS 24', 'Note RP', '', '', '', ''),
    ('',  'RELATED PARTY RELATIONSHIPS', 'ОТНОШЕНИЯ СО СВЯЗАННЫМИ СТОРОНАМИ',
     SH, NA_SRC, NA_SRC, 'Relationships', 'Отношения', 'IAS 24.13', '', '', '', '', ''),
    ('RP10100','Parent company','Материнская компания',
     NA, NA_SRC, EXT, 'Relationships','Отношения','IAS 24.13; IAS 24.17','Note RP','','','Name, country, % ownership','Наименование, страна, % владения'),
    ('RP10200','Subsidiaries','Дочерние компании',
     NA, NA_SRC, EXT, 'Relationships','Отношения','IAS 24.13; IAS 24.17','Note RP','','','',''),
    ('RP10300','Associates and joint ventures','Ассоциированные компании и СП',
     NA, NA_SRC, EXT, 'Relationships','Отношения','IAS 24.13','Note RP','','','',''),
    ('RP10400','Key management personnel (KMP)','Ключевой управленческий персонал (КУП)',
     NA, NA_SRC, EXT, 'Relationships','Отношения','IAS 24.9; IAS 24.16','Note RP','','','',''),
    ('',  'TRANSACTIONS WITH RELATED PARTIES', 'ОПЕРАЦИИ СО СВЯЗАННЫМИ СТОРОНАМИ',
     SH, NA_SRC, NA_SRC, 'Transactions', 'Операции', 'IAS 24.17', '', '', '', '', ''),
    ('RP20100','Sales of goods / services to related parties','Продажи товаров/услуг связанным сторонам',
     LI, AM, JD, 'Transactions','Операции','IAS 24.17(a)','Note RP','+','',
     'Tagged in journal if RP dimension exists','Если ведётся аналитика по связанным сторонам'),
    ('RP20200','Purchases of goods / services from related parties','Покупки у связанных сторон',
     LI, AM, JD, 'Transactions','Операции','IAS 24.17(b)','Note RP','-','','',''),
    ('RP20300','Loans granted to related parties','Займы выданные связанным сторонам',
     LI, AM, JD, 'Transactions','Операции','IAS 24.17(d)','Note RP','-','','',''),
    ('RP20400','Loans received from related parties','Займы полученные от связанных сторон',
     LI, AM, JD, 'Transactions','Операции','IAS 24.17(d)','Note RP','+','','',''),
    ('RP20500','Guarantees given to / received from related parties','Гарантии выданные/полученные',
     NA, NA_SRC, EXT, 'Transactions','Операции','IAS 24.17(e)','Note RP','','','',''),
    ('RP20600','Key management personnel compensation (total)','Вознаграждения КУП (итого)',
     LI, AM, JD, 'Transactions','Операции','IAS 24.17; IAS 24.16','Note RP','-','',
     'Short-term benefits, post-employment, share-based, termination, LTI',
     'Краткоср. выплаты, пост-трудовые, акц. вознаграждения, увольнение, LTI'),
    ('',  'OUTSTANDING BALANCES WITH RELATED PARTIES', 'ОСТАТКИ ПО ОПЕРАЦИЯМ СО СВЯЗАННЫМИ СТОРОНАМИ',
     SH, NA_SRC, NA_SRC, 'Balances', 'Остатки', 'IAS 24.18', '', '', '', '', ''),
    ('RP30100','Receivables from related parties','Дебиторка от связанных сторон',
     LI, AM, TB, 'Balances','Остатки','IAS 24.18(a)','Note RP','+','',
     'Included in BS10200 or BS10300','Включена в BS10200 или BS10300'),
    ('RP30200','Payables to related parties','Кредиторка перед связанными сторонами',
     LI, AM, TB, 'Balances','Остатки','IAS 24.18(a)','Note RP','-','',
     'Included in BS60100 or BS60200','Включена в BS60100 или BS60200'),
    ('RP30300','Loans receivable from related parties (current + NC)','Займы к получению от связанных (крат. + долг.)',
     LI, AM, TB, 'Balances','Остатки','IAS 24.18(a)','Note RP','+','','',''),
    ('RP30400','Loans payable to related parties (current + NC)','Займы к уплате связанным (крат. + долг.)',
     LI, AM, TB, 'Balances','Остатки','IAS 24.18(a)','Note RP','-','','',''),
    ('RP30500','Provision for doubtful related party balances','Резерв по сомнительным остаткам со связанными',
     LI, AM, TB, 'Balances','Остатки','IAS 24.18(b)','Note RP','-','','',''),
]

SEGMENTS_ROWS = [
    ('',  'SEGMENT INFORMATION — IFRS 8', 'ИНФОРМАЦИЯ ПО СЕГМЕНТАМ — МСФО (IFRS) 8',
     H, NA_SRC, NA_SRC, '', '', 'IFRS 8', 'Note SEG', '', '', '', ''),
    ('',  'NOTE: Segment data requires cost centre / profit centre tagging in COA or journal',
     'ПРИМЕЧАНИЕ: Данные сегментов требуют аналитики по МВО / ЦП в плане счетов или проводках',
     SH, NA_SRC, NA_SRC, '', '', 'IFRS 8.20', '', '', '', '', ''),
    ('',  'SEGMENT PROFIT OR LOSS', 'ПРИБЫЛЬ ИЛИ УБЫТОК СЕГМЕНТА',
     SH, NA_SRC, NA_SRC, 'Segment P&L', 'Сегмент ОПУ', 'IFRS 8.23', '', '', '', '', ''),
    ('SG10100','External revenue — Segment A','Внешняя выручка — Сегмент A',
     LI, AM, JD, 'Segment P&L','Сегмент ОПУ','IFRS 8.23(a)','Note SEG','+','',
     'From cost centre / segment tagging in journal','Из аналитики МВО/сегмента в проводках'),
    ('SG10200','External revenue — Segment B','Внешняя выручка — Сегмент B',
     LI, AM, JD, 'Segment P&L','Сегмент ОПУ','IFRS 8.23(a)','Note SEG','+','','',''),
    ('SG10300','Inter-segment revenue — Segment A','Внутренняя выручка — Сегмент A',
     LI, AM, JD, 'Segment P&L','Сегмент ОПУ','IFRS 8.23(b)','Note SEG','+','','',''),
    ('SG10400','Inter-segment revenue — Segment B','Внутренняя выручка — Сегмент B',
     LI, AM, JD, 'Segment P&L','Сегмент ОПУ','IFRS 8.23(b)','Note SEG','+','','',''),
    ('SG10500','Segment profit/(loss) — Segment A','Прибыль/(убыток) сегмента — A',
     LI, AM, JD, 'Segment P&L','Сегмент ОПУ','IFRS 8.23','Note SEG','+/-','','',''),
    ('SG10600','Segment profit/(loss) — Segment B','Прибыль/(убыток) сегмента — B',
     LI, AM, JD, 'Segment P&L','Сегмент ОПУ','IFRS 8.23','Note SEG','+/-','','',''),
    ('SG10700','Unallocated / corporate / eliminations','Нераспределённые / корпоративные / элиминации',
     LI, AM, JD, 'Segment P&L','Сегмент ОПУ','IFRS 8.28','Note SEG','+/-','','',''),
    ('SG10800','TOTAL — RECONCILIATION TO IS','ИТОГО — СВЕРКА С ОПУ',
     TO, CS, CALC, 'Segment P&L','Сегмент ОПУ','IFRS 8.28','Note SEG','+','',
     'SG10100+SG10200+SG10700 eliminations  →  = IS10100','= IS10100'),
    # Segment assets
    ('',  'SEGMENT ASSETS', 'АКТИВЫ СЕГМЕНТА',
     SH, NA_SRC, NA_SRC, 'Segment Assets', 'Активы сегмента', 'IFRS 8.23(d)', '', '', '', '', ''),
    ('SG20100','Segment assets — Segment A','Активы сегмента — A',
     LI, AM, TB, 'Segment Assets','Активы сегмента','IFRS 8.23(d)','Note SEG','+','','',''),
    ('SG20200','Segment assets — Segment B','Активы сегмента — B',
     LI, AM, TB, 'Segment Assets','Активы сегмента','IFRS 8.23(d)','Note SEG','+','','',''),
    ('SG20300','Unallocated assets','Нераспределённые активы',
     LI, AM, TB, 'Segment Assets','Активы сегмента','IFRS 8.28','Note SEG','+','','',''),
    ('SG20400','TOTAL ASSETS — RECONCILIATION TO BS','ИТОГО АКТИВЫ — СВЕРКА С БАЛАНСОМ',
     TO, CS, CALC, 'Segment Assets','Активы сегмента','IFRS 8.28','Note SEG','+','',
     'SG20100+SG20200+SG20300  →  = BS30000','= BS30000'),
    # Geographic information
    ('',  'GEOGRAPHIC INFORMATION (IFRS 8.33)', 'ГЕОГРАФИЧЕСКАЯ ИНФОРМАЦИЯ (МСФО 8.33)',
     SH, NA_SRC, NA_SRC, 'Geography', 'География', 'IFRS 8.33', '', '', '', '', ''),
    ('SG30100','Revenue — Domestic','Выручка — Внутренний рынок',
     LI, AM, JD, 'Geography','География','IFRS 8.33(a)','Note SEG','+','','',''),
    ('SG30200','Revenue — Foreign (by material country)','Выручка — Иностранный (по сущ. странам)',
     LI, AM, JD, 'Geography','География','IFRS 8.33(a)','Note SEG','+','','',''),
    ('SG30300','Non-current assets by country of domicile','Долгоср. активы по стране регистрации',
     LI, AM, TB, 'Geography','География','IFRS 8.33(b)','Note SEG','+','','',''),
]

EPS_ROWS = [
    ('',  'EARNINGS PER SHARE — IAS 33', 'ПРИБЫЛЬ НА АКЦИЮ — МСФО (IAS) 33',
     H, NA_SRC, NA_SRC, '', '', 'IAS 33', 'Note 30', '', '', '', ''),
    ('',  'BASIC EPS CALCULATION', 'РАСЧЁТ БАЗОВОЙ ПНА',
     SH, NA_SRC, NA_SRC, 'Basic EPS', 'Базовая ПНА', 'IAS 33.66', '', '', '', '', ''),
    ('EP10100','Profit/(loss) attributable to ordinary equity holders (continuing)','Прибыль/(убыток) для расчёта баз. ПНА (продолж.)',
     LI, CS, XRF, 'Basic EPS','Базовая ПНА','IAS 33.12','Note 30','+','',
     '= IS100100 (continuing operations portion)','= IS100100 (продолжающаяся деятельность)'),
    ('EP10200','Weighted average ordinary shares outstanding — basic','Средневзвеш. кол-во обыкн. акций — базовое',
     LI, NA_SRC, EXT, 'Basic EPS','Базовая ПНА','IAS 33.19','Note 30','+','',
     'Adjusted for share splits, bonus issues (IAS 33.26)',
     'С учётом дроблений, бонусных выпусков (МСФО 33.26)'),
    ('EP10300','BASIC EPS — CONTINUING OPERATIONS','БАЗОВАЯ ПНА — ПРОДОЛЖАЮЩАЯСЯ ДЕЯТ.',
     TO, CA, CALC, 'Basic EPS','Базовая ПНА','IAS 33.66(a)','Note 30','','','EP10100 / EP10200',''),
    ('EP10400','Profit/(loss) from discontinued operations (for EPS)','Прибыль/(убыток) прекращённой деят. для ПНА',
     LI, CS, XRF, 'Basic EPS','Базовая ПНА','IAS 33.66; IFRS 5.33(d)','Note 30','+/-','','= IS90100 (attributable to owners)',''),
    ('EP10500','BASIC EPS — TOTAL','БАЗОВАЯ ПНА — ИТОГО',
     TO, CA, CALC, 'Basic EPS','Базовая ПНА','IAS 33.66(a)','Note 30','','','(EP10100+EP10400) / EP10200',''),
    # Diluted EPS
    ('',  'DILUTED EPS CALCULATION', 'РАСЧЁТ РАЗВОДНЁННОЙ ПНА',
     SH, NA_SRC, NA_SRC, 'Diluted EPS', 'Разводнённая ПНА', 'IAS 33.66', '', '', '', '', ''),
    ('EP20100','Numerator adjustment for dilutive instruments','Числитель: корр. по разводняющим инструментам',
     LI, NA_SRC, EXT, 'Diluted EPS','Разводнённая ПНА','IAS 33.33','Note 30','+/-','',
     'E.g. convertible bond interest saved (net of tax)','Напр. проценты по конв. облигациям (после налогов)'),
    ('EP20200','Weighted average diluted shares (basic + dilutive)','Средневзвеш. разводнённые акции',
     LI, NA_SRC, EXT, 'Diluted EPS','Разводнённая ПНА','IAS 33.36','Note 30','+','',
     'EP10200 + dilutive options, warrants, convertibles (treasury stock method)',
     'EP10200 + разводняющие опционы, варранты, конвертируемые'),
    ('EP20300','DILUTED EPS — CONTINUING OPERATIONS','РАЗВОДНЁННАЯ ПНА — ПРОДОЛЖАЮЩАЯСЯ ДЕЯТ.',
     TO, CA, CALC, 'Diluted EPS','Разводнённая ПНА','IAS 33.66(b)','Note 30','','',
     '(EP10100+EP20100) / EP20200',''),
    ('EP20400','DILUTED EPS — TOTAL','РАЗВОДНЁННАЯ ПНА — ИТОГО',
     TO, CA, CALC, 'Diluted EPS','Разводнённая ПНА','IAS 33.66(b)','Note 30','','',
     '(EP10100+EP10400+EP20100) / EP20200',''),
]

GOODWILL_ROWS = [
    ('',  'GOODWILL IMPAIRMENT TEST — IAS 36', 'ТЕСТ НА ОБЕСЦЕНЕНИЕ ГУДВИЛА — МСФО (IAS) 36',
     H, NA_SRC, NA_SRC, '', '', 'IAS 36; IFRS 3', 'Note 4', '', '', '', ''),
    # Goodwill rollforward
    ('',  'GOODWILL ROLLFORWARD BY CGU', 'ДВИЖЕНИЕ ГУДВИЛА ПО ЕГЕ',
     SH, NA_SRC, NA_SRC, 'Goodwill', 'Гудвил', 'IAS 36.134(a); IFRS 3.B67', '', '', '', '', ''),
    ('GW10100','Goodwill — opening balance','Гудвил — начало периода',
     RO, AM, TB, 'Goodwill','Гудвил','IAS 36.134(a)','Note 4','+','','',''),
    ('GW10200','Goodwill acquired in business combinations','Гудвил от объединений бизнеса',
     RM, AM, JD, 'Goodwill','Гудвил','IFRS 3.B67; IAS 36.134','Note 4','+','','',''),
    ('GW10300','Impairment losses recognised','Убытки от обесценения признанные',
     RM, AM, TBT, 'Goodwill','Гудвил','IAS 36.80; IAS 36.134(b)','Note 4','-','',
     'Cross-ref: IS impairment line','Ссылка: строка обесценения в ОПУ'),
    ('GW10400','Disposals (goodwill derecognised)','Списание гудвила при выбытии',
     RM, AM, JD, 'Goodwill','Гудвил','IFRS 3; IAS 36','Note 4','-','','',''),
    ('GW10500','FX translation','Курсовые разницы',
     RM, CA, JD, 'Goodwill','Гудвил','IAS 21','Note 4','+/-','','',''),
    ('GW10600','Goodwill — closing balance','Гудвил — конец периода',
     RC, CA, CALC, 'Goodwill','Гудвил','IAS 36.134(a)','Note 4','+','',
     'GW10100+GW10200-GW10300-GW10400±GW10500  →  = BS20400','= BS20400'),
    # CGU impairment test
    ('',  'CGU IMPAIRMENT TEST DISCLOSURES (IAS 36.134)', 'РАСКРЫТИЯ ТЕСТА НА ОБЕСЦЕНЕНИЕ ЕГЕ (МСФО 36.134)',
     SH, NA_SRC, NA_SRC, 'CGU Test', 'Тест ЕГЕ', 'IAS 36.134', '', '', '', '', ''),
    ('GW20100','Goodwill allocated to CGU (by CGU)','Гудвил, распределённый по ЕГЕ',
     DI, NA_SRC, EXT, 'CGU Test','Тест ЕГЕ','IAS 36.134(a)','Note 4','+','','Annual test required','Ежегодный тест'),
    ('GW20200','Recoverable amount (higher of FVLCTS / VIU)','Возмещаемая стоимость (max(СС-расходы, ЦИИ))',
     NA, NA_SRC, EXT, 'CGU Test','Тест ЕГЕ','IAS 36.134(c)','Note 4','','','From management valuation','От оценки менеджмента'),
    ('GW20300','Method: Value in Use (VIU) — discount rate','Метод: Ценность от использования — ставка дисконт.',
     NA, NA_SRC, EXT, 'CGU Test','Тест ЕГЕ','IAS 36.134(d)','Note 4','','','WACC / pre-tax discount rate','WACC / ставка до налогов'),
    ('GW20400','Key assumptions: growth rate (terminal)','Ключевые допущения: темп роста (терминальный)',
     NA, NA_SRC, EXT, 'CGU Test','Тест ЕГЕ','IAS 36.134(d)','Note 4','','','',''),
    ('GW20500','Headroom / (impairment) by CGU','Запас / (обесценение) по ЕГЕ',
     NA, NA_SRC, EXT, 'CGU Test','Тест ЕГЕ','IAS 36.134(f)','Note 4','','','Recoverable - Carrying amount','Возмещаемая - Балансовая стоимость'),
    ('GW20600','Sensitivity analysis: impact of key assumptions','Анализ чувствительности: влияние ключевых допущений',
     NA, NA_SRC, EXT, 'CGU Test','Тест ЕГЕ','IAS 36.134(f)(iii)','Note 4','','','',''),
]


# ══════════════════════════════════════════════════════════════════════════════
# MAIN — BUILD ALL FILES
# ══════════════════════════════════════════════════════════════════════════════

def add_legend_sheet(wb):
    ws = wb.create_sheet(title='LEGEND')
    ws.sheet_properties.tabColor = 'FFF000'
    set_col_widths(ws)
    write_col_header(ws)

    legend_rows = [
        # Row types
        ('',  '══ ROW TYPES / ТИПЫ СТРОК ══', '══ ROW TYPES / ТИПЫ СТРОК ══',
         H, '', '', '', '', '', '', '', '', '', ''),
        ('',  'section_header',   'Заголовок раздела (крупный)',     'section_header',   '','','','','','','','','',''),
        ('',  'subsection_header','Подзаголовок раздела',            'subsection_header','','','','','','','','','',''),
        ('',  'rollforward_header','Заголовок таблицы движения',     'rollforward_header','','','','','','','','','',''),
        ('',  'line_item',        'Строка маппинга (данные)',         'line_item',        '','','','','','','','','',''),
        ('',  'subtotal',         'Промежуточный итог (авто-расчёт)','subtotal',          '','','','','','','','','',''),
        ('',  'total',            'Итоговая строка',                  'total',            '','','','','','','','','',''),
        # Mapping types
        ('',  '══ MAPPING TYPES / ТИПЫ МАППИНГА ══', '══ MAPPING TYPES / ТИПЫ МАППИНГА ══',
         H, '', '', '', '', '', '', '', '', '', ''),
        ('',  'account_mapping',  'Прямой маппинг → счёт из ПС',    LI,'account_mapping','','','','IAS / IFRS','','',
         'Заполни COA Account Code ↓','',''),
        ('',  'rollforward_open', 'Остаток на начало (ПС)',          LI,'rollforward_open','','','','','','','','',''),
        ('',  'rollforward_move', 'Движение (оборот ПС / журнал)',   LI,'rollforward_move','','','','','','','','',''),
        ('',  'rollforward_close','Остаток на конец (расчёт/ПС)',    LI,'rollforward_close','','','','','','','','',''),
        ('',  'calculated',       'Расчётная строка (формула)',       LI,'calculated',     '','','','','','','','',''),
        ('',  'cross_statement',  'Ссылка из другого отчёта/ноты',   LI,'cross_statement','','','','','','','','',''),
        ('',  'disaggregation',   'Детализация (разбивка) строки',   LI,'disaggregation', '','','','','','','','',''),
        ('',  'narrative',        'Только текст / нет суммы',        LI,'narrative',      '','','','','','','','',''),
        # Data sources
        ('',  '══ DATA SOURCES / ИСТОЧНИКИ ДАННЫХ ══', '══ DATA SOURCES / ИСТОЧНИКИ ДАННЫХ ══',
         H, '', '', '', '', '', '', '', '', '', ''),
        ('',  'TB_BALANCE',    'ОСВ — остаток на начало/конец',  LI,'','TB_BALANCE','','','','','','','',''),
        ('',  'TB_TURNOVER',   'ОСВ — оборот за период',         LI,'','TB_TURNOVER','','','','','','','',''),
        ('',  'JOURNAL_DETAIL','Журнал проводок',                 LI,'','JOURNAL_DETAIL','','','','','','','',''),
        ('',  'SUBLEDGER_AR',  'Суб-леджер дебиторки (CRM/ERP)', LI,'','SUBLEDGER_AR','','','','','','','',''),
        ('',  'SUBLEDGER_AP',  'Суб-леджер кредиторки',          LI,'','SUBLEDGER_AP','','','','','','','',''),
        ('',  'EXTERNAL_DATA', 'Внешние данные (оценщик, юрист, актуарий)', LI,'','EXTERNAL_DATA','','','','','','','',''),
        ('',  'CALCULATED',    'Формула из других строк',         LI,'','CALCULATED','','','','','','','',''),
        ('',  'CROSS_REF',     'Ссылка между отчётами/нотами',    LI,'','CROSS_REF','','','','','','','',''),
        # Cross-statement reconciliation
        ('',  '══ KEY CROSS-STATEMENT LINKS / КЛЮЧЕВЫЕ СВЕРКИ ══',
         '══ KEY CROSS-STATEMENT LINKS / КЛЮЧЕВЫЕ СВЕРКИ ══', H, '', '', '', '', '', '', '', '', '', ''),
        ('',  'BS30000 = BS80000',         'Баланс: Итого активы = Итого капитал и обязательства',
         LI,'cross_statement','CROSS_REF','Balance Sheet','Баланс','IAS 1.54','','','','Fundamental balance check',''),
        ('',  'CF40300 = BS10100',         'ДС в конце КПД = ДС в Балансе',
         LI,'cross_statement','CROSS_REF','CF → BS','КПД → Баланс','IAS 7.45','','','','',''),
        ('',  'CF10100 = IS60000',         'КПД: начало = PBT из ОПУ',
         LI,'cross_statement','CROSS_REF','CF → IS','КПД → ОПУ','IAS 7.18(b)','','','','',''),
        ('',  'SCE80000 = BS41200',        'Изм.капитала: итог = Капитал в Балансе',
         LI,'cross_statement','CROSS_REF','SCE → BS','Изм.кап → Баланс','IAS 1.106(c)','','','','',''),
        ('',  'SCE60100 = IS100000',       'Изм.кап: прибыль = Итого прибыль ОПУ',
         LI,'cross_statement','CROSS_REF','SCE → IS','Изм.кап → ОПУ','IAS 1.106(d)(i)','','','','',''),
        ('',  'PPE30200 = BS20100',        'Прим.ОС: остат.стоимость = Баланс',
         LI,'cross_statement','CROSS_REF','NOTE_PPE → BS','Прим.ОС → Баланс','IAS 16.73(d)','','','','',''),
        ('',  'LL10800 = BS50200+BS60600', 'Прим.Аренда: обяз. = Баланс (долг+крат)',
         LI,'cross_statement','CROSS_REF','NOTE_LEASES → BS','Аренда → Баланс','IFRS 16.47(b)','','','','',''),
        ('',  'RV10300 = BS10200',         'Прим.Дебиторка (нетто) = Баланс',
         LI,'cross_statement','CROSS_REF','NOTE_RECV → BS','Деб. → Баланс','IFRS 9; IAS 1','','','','',''),
        ('',  'DB30100 = BS50400',         'Прим.ОПВ: чистое обяз. = Баланс',
         LI,'cross_statement','CROSS_REF','NOTE_EMP → BS','ОПВ → Баланс','IAS 19.63','','','','',''),
        ('',  'DT10700 = BS20900-BS50300', 'Прим.ОНА/ОНО: нетто = Баланс',
         LI,'cross_statement','CROSS_REF','NOTE_TAX → BS','ОНА/ОНО → Баланс','IAS 12.81(g)','','','','',''),
        ('',  'RE10800 = IS10100',         'Прим.Выручка: итого = ОПУ',
         LI,'cross_statement','CROSS_REF','NOTE_REVENUE → IS','Выручка → ОПУ','IFRS 15.113','','','','',''),
        ('',  'SG10800 = IS10100',         'Прим.Сегменты: сверка = ОПУ',
         LI,'cross_statement','CROSS_REF','NOTE_SEG → IS','Сег → ОПУ','IFRS 8.28','','','','',''),
        ('',  'DT30700 = IS70100',         'Прим.Налог: сверка ставки = ОПУ',
         LI,'cross_statement','CROSS_REF','NOTE_TAX → IS','Налог → ОПУ','IAS 12.81(c)','','','','',''),
    ]
    even = True
    for i, row in enumerate(legend_rows, 2):
        write_row(ws, i, row, even)
        if row[3] == 'line_item':
            even = not even
    return ws


def add_coa_mapping_sheet(wb):
    """COA Mapping template — user pastes their chart of accounts here"""
    ws = wb.create_sheet(title='COA_MAPPING')
    ws.sheet_properties.tabColor = 'FF6600'

    coa_cols = [
        ('COA Account Code\nКод счёта (ваш)', 22),
        ('Account Name (EN)\nНаименование счёта (EN)', 40),
        ('Наименование счёта (RU)', 40),
        ('Account Type\nТип счёта', 16),
        ('IFRS Code Mapped\nКод МСФО (маппинг)', 16),
        ('Sheet / Statement\nЛист / Отчёт', 18),
        ('Line Item (EN) — auto reference\nСтатья (EN)', 40),
        ('Наименование (RU) — авто', 40),
        ('Sign Multiplier\nМножитель знака', 14),
        ('Mapping Confirmed\nМаппинг подтверждён', 18),
        ('Notes / Comments\nКомментарии', 35),
    ]

    for i, (hdr, w) in enumerate(coa_cols, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
        c = ws.cell(row=1, column=i, value=hdr)
        c.fill = fill('BF8F00')
        c.font = Font(name='Calibri', bold=True, color='FFFFFF', size=10)
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = BRD
    ws.row_dimensions[1].height = 36

    # Instructions in row 2
    ws.cell(row=2, column=1, value='← Paste your COA codes here').font = Font(italic=True, color='7F7F7F', size=9)
    ws.cell(row=2, column=5, value='← Enter IFRS code from mapping files (e.g. BS10100)').font = Font(italic=True, color='7F7F7F', size=9)

    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f'A1:{get_column_letter(len(coa_cols))}1'

    # Sample rows (3 examples)
    samples = [
        ('10110', 'Cash in hand', 'Касса', 'Asset', 'BS10100', '01_BS', 'Cash and cash equivalents', 'Денежные средства', '+1', 'Yes', ''),
        ('51010', 'Current account — Bank A', 'Расчётный счёт — Банк A', 'Asset', 'BS10100', '01_BS', 'Cash and cash equivalents', 'Денежные средства', '+1', 'Yes', ''),
        ('62010', 'Trade receivables — customers', 'Дебиторка — покупатели', 'Asset', 'BS10200', '01_BS', 'Trade receivables', 'Торговая дебиторка', '+1', 'Yes', 'Gross amount before ECL'),
    ]
    for r, s in enumerate(samples, 3):
        for c, v in enumerate(s, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.fill = fill('FFF2CC')
            cell.font = Font(name='Calibri', size=9, italic=True, color='7F6000')
            cell.border = BRD
            cell.alignment = Alignment(horizontal='left', vertical='center')
    return ws


def build_file(filepath, title, tab_color, sheets_data, add_legend=False, add_coa=False):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    for sheet_title, rows in sheets_data:
        ws = make_sheet(wb, sheet_title, rows)
        ws.sheet_properties.tabColor = tab_color

    if add_legend:
        add_legend_sheet(wb)
    if add_coa:
        add_coa_mapping_sheet(wb)

    wb.save(filepath)
    print(f'  Saved: {filepath}  ({sum(len(r) for _, r in sheets_data)} data rows)')


def main():
    import os
    out = '/home/user/IFRS_accounts'
    os.makedirs(out, exist_ok=True)

    print('Generating IFRS Mapping files...')

    # 01 Balance Sheet
    build_file(
        f'{out}/01_BS_Mapping.xlsx', 'Balance Sheet', '1F3864',
        [('Balance Sheet', BS_ROWS)],
        add_legend=True, add_coa=True
    )

    # 02 Income Statement
    build_file(
        f'{out}/02_IS_Mapping.xlsx', 'Income Statement', '2E75B6',
        [('Income Statement + OCI + EPS', IS_ROWS)],
        add_legend=False, add_coa=True
    )

    # 03 Cash Flow
    build_file(
        f'{out}/03_CF_Mapping.xlsx', 'Cash Flow', '375623',
        [('Cash Flow (Indirect)', CF_ROWS)],
        add_legend=False, add_coa=True
    )

    # 04 Changes in Equity
    build_file(
        f'{out}/04_SCE_Mapping.xlsx', 'Changes in Equity', '7030A0',
        [('Changes in Equity', SCE_ROWS)],
        add_legend=False, add_coa=True
    )

    # 05 Movements (multi-sheet)
    build_file(
        f'{out}/05_Movements_Mapping.xlsx', 'Movements', '375623',
        [
            ('PPE (IAS 16)',          PPE_ROWS),
            ('Intangibles (IAS 38)',  IA_ROWS),
            ('Inv Property (IAS 40)', IP_ROWS),
            ('Leases ROU (IFRS 16)',  LEASES_ROU_ROWS),
            ('Leases Liab (IFRS 16)', LEASES_LIAB_ROWS),
            ('Provisions (IAS 37)',   PROVISIONS_ROWS),
            ('Deferred Tax (IAS 12)', DEFERRED_TAX_ROWS),
            ('Empl Benefits (IAS 19)',DBO_ROWS),
        ],
        add_legend=False, add_coa=True
    )

    # 06 Disclosures (multi-sheet)
    build_file(
        f'{out}/06_Disclosures_Mapping.xlsx', 'Disclosures', 'C00000',
        [
            ('Receivables',         RECV_ROWS),
            ('Payables',            PAYAB_ROWS),
            ('Inventories',         INVENT_ROWS),
            ('Cash Composition',    CASH_COMP_ROWS),
            ('Financial Inst.',     FIN_INST_ROWS),
            ('Credit Risk',         CREDIT_RISK_ROWS),
            ('Liquidity Risk',      LIQ_RISK_ROWS),
            ('Revenue (IFRS 15)',   REVENUE_ROWS),
            ('Related Parties',     RP_ROWS),
            ('Segments (IFRS 8)',   SEGMENTS_ROWS),
            ('EPS (IAS 33)',        EPS_ROWS),
            ('Goodwill (IAS 36)',   GOODWILL_ROWS),
        ],
        add_legend=False, add_coa=True
    )

    print('\nDone! Files generated:')
    import glob
    for f in sorted(glob.glob(f'{out}/*.xlsx')):
        size = os.path.getsize(f)
        print(f'  {os.path.basename(f):45s}  {size/1024:.0f} KB')


if __name__ == '__main__':
    main()
