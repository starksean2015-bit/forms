# -*- coding: utf-8 -*-
"""產生「表單便利店」的 Excel 範本。用法：python3 gen_templates.py <輸出資料夾>"""
import sys, os, calendar, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from openpyxl.chart import BarChart, Reference
from openpyxl.worksheet.properties import PageSetupProperties

OUT = sys.argv[1] if len(sys.argv) > 1 else 'docs'
os.makedirs(OUT, exist_ok=True)

FONT = 'Microsoft JhengHei'
BRAND, BRAND_LT, INPUT, LINE, GRAY, RED, RED_LT, ORANGE_LT = (
    '1F5F7A', 'E8F1F5', 'FFF8DC', 'B8C4CC', 'F2F4F6', 'C0392B', 'FBE4E1', 'FDEBD0')


def font(size=11, bold=False, color='222222'):
    return Font(name=FONT, size=size, bold=bold, color=color)


def fill(c):
    return PatternFill(start_color=c, end_color=c, fill_type='solid')


THIN = Side(style='thin', color=LINE)
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
LEFT = Alignment(horizontal='left', vertical='center', wrap_text=True)
RIGHT = Alignment(horizontal='right', vertical='center')
TOPLEFT = Alignment(horizontal='left', vertical='top', wrap_text=True)


def put(ws, ref, value=None, f=None, fl=None, al=None, nf=None, border=True):
    c = ws[ref]
    if value is not None:
        c.value = value
    c.font = f or font()
    if fl:
        c.fill = fill(fl)
    c.alignment = al or LEFT
    if nf:
        c.number_format = nf
    if border:
        c.border = BOX
    return c


def box(ws, rng, fl=None, f=None, al=None, nf=None):
    for row in ws[rng]:
        for c in row:
            c.border = BOX
            c.font = f or font()
            if fl:
                c.fill = fill(fl)
            if al:
                c.alignment = al
            if nf:
                c.number_format = nf


def merged(ws, rng, value=None, f=None, fl=None, al=None, nf=None, border=True):
    first = rng.split(':')[0]
    if border:
        box(ws, rng, fl=fl, f=f, al=al, nf=nf)
    ws.merge_cells(rng)
    c = ws[first]
    if value is not None:
        c.value = value
    c.font = f or font()
    if fl:
        c.fill = fill(fl)
    c.alignment = al or LEFT
    if nf:
        c.number_format = nf
    return c


def widths(ws, spec):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w


def page(ws, landscape=False, area=None):
    ws.page_setup.orientation = 'landscape' if landscape else 'portrait'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.5
    ws.page_margins.top = ws.page_margins.bottom = 0.6
    if area:
        ws.print_area = area
    ws.sheet_view.showGridLines = False


def guide(wb, title, lines):
    ws = wb.create_sheet('使用說明')
    ws.sheet_view.showGridLines = False
    widths(ws, {'A': 4, 'B': 96})
    ws['B2'].value = title + '｜使用說明'
    ws['B2'].font = font(16, True, BRAND)
    ws['B4'].value = '淺黃色儲存格＝請填寫或直接改成你的資料；白色與藍色儲存格含公式，會自動計算，請勿覆寫。'
    ws['B4'].font = font(11, True)
    ws['B4'].fill = fill(INPUT)
    ws['B4'].alignment = LEFT
    ws.row_dimensions[4].height = 34
    r = 6
    for i, t in enumerate(lines, 1):
        ws.cell(row=r, column=2, value=f'{i}. {t}').font = font(11)
        ws.cell(row=r, column=2).alignment = LEFT
        ws.row_dimensions[r].height = 20 if len(t) < 46 else 36
        r += 1
    ws.cell(row=r + 1, column=2, value='表內已填的內容都是範例，可整列清除後改填。本範本可自由用於個人與商業用途。').font = font(10, color='666666')
    return ws


# ------------------------------------------------------------------ 報價單 / 請款單
def bill(kind):
    q = kind == 'quote'
    name = '報價單' if q else '請款單'
    wb = Workbook()
    ws = wb.active
    ws.title = name
    widths(ws, {'A': 11, 'B': 36, 'C': 10, 'D': 9, 'E': 15, 'F': 16, 'G': 18})
    ws.row_dimensions[1].height = 40
    merged(ws, 'A1:G1', '報　價　單' if q else '請　款　單', font(22, True, BRAND), al=CENTER, border=False)
    ws.row_dimensions[2].height = 26
    merged(ws, 'A2:G2', '範例設計有限公司', font(14, True), INPUT, CENTER)
    merged(ws, 'A3:G3', '統一編號：00000000　｜　電話：02-0000-0000　｜　地址：台北市中正區範例路 1 號', font(10), INPUT, CENTER)

    left = (['客戶名稱', '聯絡人', '聯絡電話', 'Email'] if q else ['客戶名稱', '統一編號', '聯絡人', '專案／訂單編號'])
    left_v = (['好客戶股份有限公司', '林經理', '02-0000-1111', 'client@example.com'] if q
              else ['好客戶股份有限公司', '00000001', '林經理', 'PO-2027-015'])
    right = (['報價單號', '報價日期', '有效天數', '報價有效至'] if q else ['請款單號', '請款日期', '付款天數', '付款到期日'])
    right_v = (['Q-2027-001', dt.date(2027, 1, 4), 30] if q else ['INV-2027-001', dt.date(2027, 1, 29), 30])
    for i in range(4):
        r = 5 + i
        ws.row_dimensions[r].height = 22
        put(ws, f'A{r}', left[i], font(10, True), BRAND_LT, CENTER)
        merged(ws, f'B{r}:C{r}', left_v[i], font(), INPUT)
        put(ws, f'E{r}', right[i], font(10, True), BRAND_LT, CENTER)
        if i < 3:
            merged(ws, f'F{r}:G{r}', right_v[i], font(), INPUT, LEFT, 'yyyy/mm/dd' if i == 1 else None)
        else:
            merged(ws, f'F{r}:G{r}', '=IF(OR(F6="",F7=""),"",F6+F7)', font(), None, LEFT, 'yyyy/mm/dd')

    heads = ['項次', '品名／規格' if q else '請款項目／說明', '數量', '單位', '單價', '金額', '備註']
    ws.row_dimensions[10].height = 24
    for i, h in enumerate(heads):
        put(ws, f'{L(i + 1)}10', h, font(11, True, 'FFFFFF'), BRAND, CENTER)
    demo = ([('企業形象網站首頁設計', 1, '式', 30000, ''), ('內頁版型設計', 5, '頁', 6000, '含 RWD')] if q
            else [('企業形象網站設計－第二期款', 1, '式', 30000, '依合約第 3 條'), ('主機代管費（1–3 月）', 3, '月', 1200, '')])
    for r in range(11, 26):
        ws.row_dimensions[r].height = 21
        put(ws, f'A{r}', f'=IF(B{r}="","",ROW()-10)', al=CENTER)
        put(ws, f'B{r}', fl=INPUT)
        put(ws, f'C{r}', fl=INPUT, al=CENTER)
        put(ws, f'D{r}', fl=INPUT, al=CENTER)
        put(ws, f'E{r}', fl=INPUT, al=RIGHT, nf='#,##0')
        put(ws, f'F{r}', f'=IF(OR(C{r}="",E{r}=""),"",C{r}*E{r})', al=RIGHT, nf='#,##0')
        put(ws, f'G{r}', fl=INPUT)
    for i, d in enumerate(demo):
        r = 11 + i
        ws[f'B{r}'], ws[f'C{r}'], ws[f'D{r}'], ws[f'E{r}'], ws[f'G{r}'] = d

    put(ws, 'E26', '小計（未稅）', font(10, True), BRAND_LT, CENTER)
    put(ws, 'F26', '=SUM(F11:F25)', font(11, True), al=RIGHT, nf='#,##0')
    put(ws, 'D27', '營業稅率', font(10, True), BRAND_LT, CENTER)
    put(ws, 'E27', 0.05, font(), INPUT, CENTER, '0%')
    put(ws, 'F27', '=ROUND(F26*E27,0)', font(11), al=RIGHT, nf='#,##0')
    put(ws, 'E28', '總計（含稅）', font(11, True, 'FFFFFF'), BRAND, CENTER)
    put(ws, 'F28', '=F26+F27', font(13, True, BRAND), al=RIGHT, nf='"NT$ "#,##0')
    row = 29
    if not q:
        put(ws, 'E29', '已收款項（訂金）', font(10, True), BRAND_LT, CENTER)
        put(ws, 'F29', 15000, font(), INPUT, RIGHT, '#,##0')
        put(ws, 'E30', '本期請款金額', font(11, True, 'FFFFFF'), BRAND, CENTER)
        put(ws, 'F30', '=F28-F29', font(13, True, RED), al=RIGHT, nf='"NT$ "#,##0')
        ws.column_dimensions['E'].width = 18
        row = 31
    r0 = row + 1
    if q:
        merged(ws, f'A{r0}:G{r0}', '備註／付款條件', font(10, True), BRAND_LT)
        merged(ws, f'A{r0 + 1}:G{r0 + 4}',
               '1. 付款方式：簽約付 50%，驗收後付 50%。\n2. 交付時間：確認後 14 個工作天。\n3. 本報價單經雙方簽章後視同訂單。',
               font(10), INPUT, TOPLEFT)
        s = r0 + 6
    else:
        merged(ws, f'A{r0}:G{r0}', '匯款資訊', font(10, True), BRAND_LT)
        for i, (k, v) in enumerate([('銀行／分行', '範例銀行　範例分行（代碼 000）'), ('戶　名', '範例設計有限公司'), ('帳　號', '0000-000-000000')]):
            put(ws, f'A{r0 + 1 + i}', k, font(10, True), BRAND_LT, CENTER)
            merged(ws, f'B{r0 + 1 + i}:G{r0 + 1 + i}', v, font(), INPUT)
        merged(ws, f'A{r0 + 4}:G{r0 + 5}', '備註：請於付款到期日前匯款，匯款後煩請來信告知帳號末五碼，謝謝。', font(10), INPUT, TOPLEFT)
        s = r0 + 7
    merged(ws, f'A{s}:C{s}', '報價人簽章' if q else '請款人簽章', font(10, True), BRAND_LT, CENTER)
    merged(ws, f'E{s}:G{s}', '客戶確認簽章／日期' if q else '客戶簽收／日期', font(10, True), BRAND_LT, CENTER)
    merged(ws, f'A{s + 1}:C{s + 3}')
    merged(ws, f'E{s + 1}:G{s + 3}')
    page(ws, area=f'A1:G{s + 3}')
    if q:
        guide(wb, '報價單範本', [
            '在第 2–3 列填入你的公司名稱、統編、電話與地址。',
            '填寫客戶資料、報價單號與報價日期；「報價有效至」會依「有效天數」自動算出。',
            '在明細填品名、數量、單位、單價，金額、項次、小計、營業稅與總計會自動計算。',
            '營業稅率預設 5%，免稅或報未稅價時把稅率改成 0% 即可。',
            '明細共 15 列；需要更多列時，在第 25 列上方插入列並向下複製公式。',
            '列印或另存 PDF：版面已設定為 A4 直式、一頁寬。'])
    else:
        guide(wb, '請款單範本', [
            '在第 2–3 列填入你的公司名稱、統編、電話與地址。',
            '填寫客戶資料、請款單號與請款日期；「付款到期日」會依「付款天數」自動算出。',
            '在明細填請款項目、數量、單位、單價，金額、小計、營業稅與總計會自動計算。',
            '已收過訂金就填在「已收款項」，「本期請款金額」會自動扣除；沒有就填 0。',
            '請款單不是統一發票；需要開立發票時，仍請依規定另行開立。',
            '列印或另存 PDF：版面已設定為 A4 直式、一頁寬。'])
    wb.save(os.path.join(OUT, 'quotation.xlsx' if q else 'payment-request.xlsx'))


# ------------------------------------------------------------------ 排班表
def shift():
    wb = Workbook()
    ws = wb.active
    ws.title = '排班表'
    st = wb.create_sheet('班別設定')
    widths(st, {'A': 8, 'B': 18, 'C': 12, 'D': 12, 'E': 14, 'F': 44})
    for i, h in enumerate(['代號', '班別名稱', '上班時間', '下班時間', '工時（小時）', '說明']):
        put(st, f'{L(i + 1)}1', h, font(11, True, 'FFFFFF'), BRAND, CENTER)
    rows = [('早', '早班', '07:00', '15:00', 8, '工時請填扣除休息時間後的實際時數'),
            ('中', '中班', '15:00', '23:00', 8, ''),
            ('晚', '晚班', '23:00', '07:00', 8, ''),
            ('休', '例假／休息日', '', '', 0, '不計工時'),
            ('假', '請假／特休', '', '', 0, '不計工時')]
    for r, row in enumerate(rows, 2):
        for c, v in enumerate(row):
            put(st, f'{L(c + 1)}{r}', v, fl=INPUT, al=CENTER if c != 5 else LEFT)
    st['A8'].value = '代號可以自行修改（例如改成 A、B、C），排班表的下拉選單與統計會跟著變。'
    st['A8'].font = font(10, color='666666')
    st.sheet_view.showGridLines = False

    first, last = 3, 33                      # C..AG = 1..31 日
    ws.column_dimensions['A'].width = 12
    ws.column_dimensions['B'].width = 9
    for c in range(first, last + 1):
        ws.column_dimensions[L(c)].width = 4.3
    for c in range(34, 39):
        ws.column_dimensions[L(c)].width = 5.5
    ws.column_dimensions['AM'].width = 10
    put(ws, 'A1', '年份', font(10, True), BRAND_LT, CENTER)
    put(ws, 'B1', 2027, font(11, True), INPUT, CENTER)
    put(ws, 'A2', '月份', font(10, True), BRAND_LT, CENTER)
    put(ws, 'B2', 1, font(11, True), INPUT, CENTER)
    merged(ws, 'D1:AG2', '=B1&" 年 "&B2&" 月　排班表"', font(18, True, BRAND), al=CENTER, border=False)
    merged(ws, 'A4:A5', '姓名', font(11, True, 'FFFFFF'), BRAND, CENTER)
    merged(ws, 'B4:B5', '職務', font(11, True, 'FFFFFF'), BRAND, CENTER)
    for c in range(first, last + 1):
        n = c - first + 1
        col = L(c)
        put(ws, f'{col}4', f'=IF({n}<=DAY(DATE($B$1,$B$2+1,0)),DATE($B$1,$B$2,{n}),"")',
            font(10, True, 'FFFFFF'), BRAND, CENTER, 'd')
        put(ws, f'{col}5', f'=IF({col}4="","",CHOOSE(WEEKDAY({col}4),"日","一","二","三","四","五","六"))',
            font(9, True), BRAND_LT, CENTER)
    merged(ws, 'AH4:AL4', '各班別天數', font(10, True, 'FFFFFF'), BRAND, CENTER)
    for i in range(5):
        put(ws, f'{L(34 + i)}5', f"='班別設定'!$A${2 + i}", font(9, True), BRAND_LT, CENTER)
    merged(ws, 'AM4:AM5', '總工時', font(10, True, 'FFFFFF'), BRAND, CENTER)
    R0, R1 = 6, 20
    for r in range(R0, R1 + 1):
        ws.row_dimensions[r].height = 21
        put(ws, f'A{r}', fl=INPUT, al=CENTER)
        put(ws, f'B{r}', fl=INPUT, al=CENTER, f=font(10))
        for c in range(first, last + 1):
            put(ws, f'{L(c)}{r}', al=CENTER, f=font(10))
        for i in range(5):
            col = L(34 + i)
            put(ws, f'{col}{r}', f'=IF($A{r}="","",COUNTIF($C{r}:$AG{r},{col}$5))', font(10), al=CENTER)
        put(ws, f'AM{r}',
            f"=IF($A{r}=\"\",\"\",SUMPRODUCT(COUNTIF($C{r}:$AG{r},'班別設定'!$A$2:$A$6),'班別設定'!$E$2:$E$6))",
            font(10, True), al=CENTER)
    for i in range(5):
        r = R1 + 2 + i
        merged(ws, f'A{r}:B{r}', f"=\"「\"&'班別設定'!$A${2 + i}&\"」人數\"", font(10, True), BRAND_LT, CENTER)
        for c in range(first, last + 1):
            col = L(c)
            put(ws, f'{col}{r}', f"=IF({col}$4=\"\",\"\",COUNTIF({col}${R0}:{col}${R1},'班別設定'!$A${2 + i}))",
                font(9), al=CENTER)
    dv = DataValidation(type='list', formula1="='班別設定'!$A$2:$A$6", allow_blank=True)
    dv.error, dv.errorTitle = '請從下拉選單選擇班別代號', '班別代號'
    ws.add_data_validation(dv)
    dv.add(f'C{R0}:AG{R1}')
    area = f'C{R0}:AG{R1}'
    ws.conditional_formatting.add(f'C{R0}:AG{R1 + 6}', FormulaRule(formula=['C$4=""'], fill=fill('D9D9D9')))
    ws.conditional_formatting.add(area, CellIsRule(operator='equal', formula=['"休"'], fill=fill('E3E6E8'), font=Font(name=FONT, color='7F8C8D')))
    ws.conditional_formatting.add(area, CellIsRule(operator='equal', formula=['"假"'], fill=fill(ORANGE_LT), font=Font(name=FONT, color='B9770E')))
    ws.conditional_formatting.add(area, FormulaRule(formula=['OR(C$5="六",C$5="日")'], fill=fill('EAF2F8')))
    # 範例兩列（2027 年 1 月，1/1 為週五）
    def demo(row, name, job, work, off_wd):
        ws[f'A{row}'], ws[f'B{row}'] = name, job
        for n in range(1, 32):
            wd = dt.date(2027, 1, n).weekday()        # 0=週一
            ws[f'{L(first + n - 1)}{row}'] = '休' if wd in off_wd else work
    demo(6, '王小明', '店長', '早', (5, 6))
    demo(7, '陳怡君', '正職', '晚', (0, 1))
    ws['L7'] = '假'
    ws.freeze_panes = 'C6'
    page(ws, landscape=True, area=f'A1:AM{R1 + 6}')
    guide(wb, '排班表範本', [
        '在左上角填年份與月份，日期與星期會自動帶出；當月沒有的日期會變成灰色。',
        '在「班別設定」工作表修改班別代號、名稱與每班工時（請填扣除休息後的實際時數）。',
        '在排班表填姓名與職務，每天的格子用下拉選單選班別。',
        '右側會自動統計每人各班別天數與總工時；下方會統計每天各班別的人數。',
        '週六、週日會自動上淺藍底色；「休」為灰色、「假」為橘色（以預設代號為準）。',
        '共可排 15 人；人數更多時，在第 20 列上方插入列並向下複製公式。',
        '排班仍須符合勞動基準法（例如每 7 日至少 1 日例假、輪班間隔等），本表不會自動檢查。',
        '列印：版面已設定為 A4 橫式、一頁寬。'])
    wb.save(os.path.join(OUT, 'shift-schedule.xlsx'))


# ------------------------------------------------------------------ 收支記帳表
def ledger():
    wb = Workbook()
    ws = wb.active
    ws.title = '收支明細'
    N0, N1 = 5, 504
    widths(ws, {'A': 13, 'B': 15, 'C': 34, 'D': 13, 'E': 13, 'F': 14, 'G': 22})
    merged(ws, 'A1:G1', '收支明細表', font(18, True, BRAND), al=CENTER, border=False)
    ws.row_dimensions[1].height = 34
    put(ws, 'A2', '期初餘額', font(10, True), BRAND_LT, CENTER)
    put(ws, 'B2', 50000, font(11, True), INPUT, RIGHT, '#,##0')
    put(ws, 'E2', '目前餘額', font(10, True), BRAND_LT, CENTER)
    put(ws, 'F2', f'=B2+SUM(D{N0}:D{N1})-SUM(E{N0}:E{N1})', font(12, True, BRAND), al=RIGHT, nf='#,##0')
    for i, h in enumerate(['日期', '類別', '項目說明', '收入', '支出', '餘額', '備註']):
        put(ws, f'{L(i + 1)}4', h, font(11, True, 'FFFFFF'), BRAND, CENTER)
    for r in range(N0, N1 + 1):
        put(ws, f'A{r}', fl=INPUT, al=CENTER, nf='yyyy/mm/dd')
        put(ws, f'B{r}', fl=INPUT, al=CENTER)
        put(ws, f'C{r}', fl=INPUT)
        put(ws, f'D{r}', fl=INPUT, al=RIGHT, nf='#,##0')
        put(ws, f'E{r}', fl=INPUT, al=RIGHT, nf='#,##0')
        put(ws, f'F{r}', f'=IF(A{r}="","",$B$2+SUM(D${N0}:D{r})-SUM(E${N0}:E{r}))', al=RIGHT, nf='#,##0')
        put(ws, f'G{r}', fl=INPUT)
    demo = [(dt.date(2027, 1, 4), '業務收入', 'A 客戶專案尾款', 60000, None, ''),
            (dt.date(2027, 1, 5), '房租水電', '1 月辦公室租金', None, 18000, ''),
            (dt.date(2027, 1, 6), '餐飲', '客戶會議午餐', None, 860, '2 人'),
            (dt.date(2027, 1, 8), '交通', '高鐵 台北－台中 來回', None, 1400, ''),
            (dt.date(2027, 1, 11), '辦公用品', '印表機碳粉匣', None, 2350, ''),
            (dt.date(2027, 1, 15), '行銷廣告', '社群廣告費', None, 5000, '')]
    for i, d in enumerate(demo):
        r = N0 + i
        ws[f'A{r}'], ws[f'B{r}'], ws[f'C{r}'], ws[f'D{r}'], ws[f'E{r}'], ws[f'G{r}'] = d
    ws.freeze_panes = 'A5'
    dv = DataValidation(type='list', formula1="='類別統計'!$A$5:$A$24", allow_blank=True)
    dv.showErrorMessage = False
    ws.add_data_validation(dv)
    dv.add(f'B{N0}:B{N1}')
    page(ws)

    D = f"'收支明細'!$A${N0}:$A${N1}"
    INC = f"'收支明細'!$D${N0}:$D${N1}"
    EXP = f"'收支明細'!$E${N0}:$E${N1}"
    CAT = f"'收支明細'!$B${N0}:$B${N1}"

    m = wb.create_sheet('月報表')
    widths(m, {'A': 12, 'B': 15, 'C': 15, 'D': 15, 'E': 16, 'F': 3})
    put(m, 'A1', '年份', font(10, True), BRAND_LT, CENTER)
    put(m, 'B1', 2027, font(11, True), INPUT, CENTER)
    for i, h in enumerate(['月份', '收入', '支出', '結餘', '累計結餘']):
        put(m, f'{L(i + 1)}3', h, font(11, True, 'FFFFFF'), BRAND, CENTER)
    for n in range(1, 13):
        r = 3 + n
        put(m, f'A{r}', n, al=CENTER, nf='0" 月"')
        put(m, f'B{r}', f'=SUMIFS({INC},{D},">="&DATE($B$1,$A{r},1),{D},"<"&DATE($B$1,$A{r}+1,1))', al=RIGHT, nf='#,##0')
        put(m, f'C{r}', f'=SUMIFS({EXP},{D},">="&DATE($B$1,$A{r},1),{D},"<"&DATE($B$1,$A{r}+1,1))', al=RIGHT, nf='#,##0')
        put(m, f'D{r}', f'=B{r}-C{r}', al=RIGHT, nf='#,##0;[Red]-#,##0')
        put(m, f'E{r}', f'=SUM(D$4:D{r})', al=RIGHT, nf='#,##0;[Red]-#,##0')
    put(m, 'A16', '全年合計', font(11, True), BRAND_LT, CENTER)
    for col in 'BCD':
        put(m, f'{col}16', f'=SUM({col}4:{col}15)', font(11, True), BRAND_LT, RIGHT, '#,##0;[Red]-#,##0')
    put(m, 'E16', '', fl=BRAND_LT)
    ch = BarChart()
    ch.type, ch.grouping = 'col', 'clustered'
    ch.title = '每月收入與支出'
    ch.add_data(Reference(m, min_col=2, max_col=3, min_row=3, max_row=15), titles_from_data=True)
    ch.set_categories(Reference(m, min_col=1, min_row=4, max_row=15))
    ch.x_axis.title, ch.y_axis.title = '月份', '金額'
    ch.roundedCorners = False
    ch.legend.overlay = False
    ch.title.overlay = False
    ch.x_axis.title.overlay = False
    ch.y_axis.title.overlay = False
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.height, ch.width = 8.5, 17
    m.add_chart(ch, 'G3')
    m.sheet_view.showGridLines = False

    c = wb.create_sheet('類別統計')
    widths(c, {'A': 18, 'B': 15, 'C': 15, 'D': 16})
    merged(c, 'A1:D1', '類別統計', font(16, True, BRAND), al=CENTER, border=False)
    put(c, 'A2', '統計年份', font(10, True), BRAND_LT, CENTER)
    put(c, 'B2', "='月報表'!B1", font(11, True), al=CENTER)
    for i, h in enumerate(['類別（可自行增修）', '收入合計', '支出合計', '占總支出比例']):
        put(c, f'{L(i + 1)}4', h, font(11, True, 'FFFFFF'), BRAND, CENTER)
    cats = ['薪資收入', '業務收入', '其他收入', '餐飲', '交通', '房租水電', '辦公用品', '進貨成本',
            '行銷廣告', '稅費', '保險', '醫療', '娛樂', '其他支出']
    yr0, yr1 = '">="&DATE($B$2,1,1)', '"<"&DATE($B$2+1,1,1)'
    for i in range(20):
        r = 5 + i
        put(c, f'A{r}', cats[i] if i < len(cats) else None, fl=INPUT, al=CENTER)
        put(c, f'B{r}', f'=IF($A{r}="","",SUMIFS({INC},{CAT},$A{r},{D},{yr0},{D},{yr1}))', al=RIGHT, nf='#,##0')
        put(c, f'C{r}', f'=IF($A{r}="","",SUMIFS({EXP},{CAT},$A{r},{D},{yr0},{D},{yr1}))', al=RIGHT, nf='#,##0')
        put(c, f'D{r}', f'=IF(OR($A{r}="",$C$25=0),"",C{r}/$C$25)', al=RIGHT, nf='0.0%')
    put(c, 'A25', '合計', font(11, True), BRAND_LT, CENTER)
    put(c, 'B25', '=SUM(B5:B24)', font(11, True), BRAND_LT, RIGHT, '#,##0')
    put(c, 'C25', '=SUM(C5:C24)', font(11, True), BRAND_LT, RIGHT, '#,##0')
    put(c, 'D25', '', fl=BRAND_LT)
    c.sheet_view.showGridLines = False
    guide(wb, '收支記帳表範本', [
        '在「收支明細」填期初餘額，之後每筆收支填一列：日期、類別（下拉選單）、說明、收入或支出金額。',
        '「餘額」與上方「目前餘額」會自動計算。',
        '「月報表」會依年份自動彙總每月收入、支出、結餘，並畫出長條圖；換年度時改左上角年份。',
        '「類別統計」會彙總各類別全年金額與占比；類別名稱可直接修改或新增（最多 20 個），下拉選單會同步更新。',
        '明細可填 500 筆；不夠用時，選取最後幾列向下拖曳複製即可。',
        '日期請用 2027/1/4 這種格式輸入，月報表才抓得到。'])
    wb.save(os.path.join(OUT, 'income-expense-ledger.xlsx'))


# ------------------------------------------------------------------ 庫存管理表
def inventory():
    wb = Workbook()
    ws = wb.active
    ws.title = '庫存總表'
    I0, I1, T0, T1 = 5, 104, 5, 1004
    widths(ws, {'A': 11, 'B': 22, 'C': 24, 'D': 8, 'E': 11, 'F': 11, 'G': 11, 'H': 11, 'I': 11, 'J': 11, 'K': 13, 'L': 10})
    merged(ws, 'A1:L1', '庫存總表', font(18, True, BRAND), al=CENTER, border=False)
    ws.row_dimensions[1].height = 34
    put(ws, 'A2', '品項數', font(10, True), BRAND_LT, CENTER)
    put(ws, 'B2', f'=COUNTA(A{I0}:A{I1})', font(11, True), al=CENTER)
    put(ws, 'D2', '需補貨', font(10, True), BRAND_LT, CENTER)
    put(ws, 'E2', f'=COUNTIF(L{I0}:L{I1},"需補貨")+COUNTIF(L{I0}:L{I1},"缺貨")', font(11, True, RED), al=CENTER)
    merged(ws, 'I2:J2', '庫存總金額', font(10, True), BRAND_LT, CENTER)
    merged(ws, 'K2:L2', f'=SUM(K{I0}:K{I1})', font(12, True, BRAND), al=RIGHT, nf='"NT$ "#,##0')
    heads = ['品號', '品名', '規格', '單位', '單位成本', '期初庫存', '安全庫存', '累計入庫', '累計出庫', '現有庫存', '庫存金額', '狀態']
    for i, h in enumerate(heads):
        put(ws, f'{L(i + 1)}4', h, font(11, True, 'FFFFFF'), BRAND, CENTER)
    TB, TIN, TOUT = (f"'進出貨明細'!$B${T0}:$B${T1}", f"'進出貨明細'!$D${T0}:$D${T1}", f"'進出貨明細'!$E${T0}:$E${T1}")
    for r in range(I0, I1 + 1):
        for col in 'ABCD':
            put(ws, f'{col}{r}', fl=INPUT, al=CENTER if col in 'AD' else LEFT)
        put(ws, f'E{r}', fl=INPUT, al=RIGHT, nf='#,##0.##')
        put(ws, f'F{r}', fl=INPUT, al=RIGHT, nf='#,##0')
        put(ws, f'G{r}', fl=INPUT, al=RIGHT, nf='#,##0')
        put(ws, f'H{r}', f'=IF($A{r}="","",SUMIF({TB},$A{r},{TIN}))', al=RIGHT, nf='#,##0')
        put(ws, f'I{r}', f'=IF($A{r}="","",SUMIF({TB},$A{r},{TOUT}))', al=RIGHT, nf='#,##0')
        put(ws, f'J{r}', f'=IF($A{r}="","",F{r}+H{r}-I{r})', font(11, True), al=RIGHT, nf='#,##0')
        put(ws, f'K{r}', f'=IF($A{r}="","",J{r}*E{r})', al=RIGHT, nf='#,##0')
        put(ws, f'L{r}', f'=IF($A{r}="","",IF(J{r}<=0,"缺貨",IF(J{r}<G{r},"需補貨","正常")))', al=CENTER)
    items = [('A001', 'A4 影印紙', '70 磅，500 張／包', '包', 95, 40, 20),
             ('A002', '黑色原子筆', '0.5 mm，12 支／盒', '盒', 120, 15, 10),
             ('B001', '瓦楞紙箱', '30×20×15 cm', '個', 12, 200, 100)]
    for i, it in enumerate(items):
        for j, v in enumerate(it):
            ws[f'{L(j + 1)}{I0 + i}'] = v
    rng = f'L{I0}:L{I1}'
    ws.conditional_formatting.add(rng, CellIsRule(operator='equal', formula=['"需補貨"'], fill=fill(ORANGE_LT), font=Font(name=FONT, bold=True, color='B9770E')))
    ws.conditional_formatting.add(rng, CellIsRule(operator='equal', formula=['"缺貨"'], fill=fill(RED_LT), font=Font(name=FONT, bold=True, color=RED)))
    ws.freeze_panes = 'C5'
    page(ws, landscape=True)

    t = wb.create_sheet('進出貨明細')
    widths(t, {'A': 13, 'B': 11, 'C': 24, 'D': 11, 'E': 11, 'F': 22, 'G': 12, 'H': 22})
    merged(t, 'A1:H1', '進出貨明細', font(18, True, BRAND), al=CENTER, border=False)
    t.row_dimensions[1].height = 34
    t['A2'].value = '每次進貨或出貨填一列；品號用下拉選單選，品名會自動帶出。'
    t['A2'].font = font(10, color='666666')
    for i, h in enumerate(['日期', '品號', '品名', '入庫數量', '出庫數量', '單據號碼／對象', '經手人', '備註']):
        put(t, f'{L(i + 1)}4', h, font(11, True, 'FFFFFF'), BRAND, CENTER)
    for r in range(T0, T1 + 1):
        put(t, f'A{r}', fl=INPUT, al=CENTER, nf='yyyy/mm/dd')
        put(t, f'B{r}', fl=INPUT, al=CENTER)
        put(t, f'C{r}', f"=IF(B{r}=\"\",\"\",IFERROR(INDEX('庫存總表'!$B${I0}:$B${I1},MATCH(B{r},'庫存總表'!$A${I0}:$A${I1},0)),\"查無品號\"))")
        put(t, f'D{r}', fl=INPUT, al=RIGHT, nf='#,##0')
        put(t, f'E{r}', fl=INPUT, al=RIGHT, nf='#,##0')
        for col in 'FGH':
            put(t, f'{col}{r}', fl=INPUT)
    tx = [(dt.date(2027, 1, 5), 'A001', 20, None, '進貨單 P-0105／範例文具行', '王小明'),
          (dt.date(2027, 1, 7), 'A001', None, 35, '業務部領用', '陳怡君'),
          (dt.date(2027, 1, 8), 'A002', None, 8, '行政部領用', '陳怡君'),
          (dt.date(2027, 1, 12), 'B001', None, 60, '出貨單 S-0112', '王小明')]
    for i, x in enumerate(tx):
        r = T0 + i
        t[f'A{r}'], t[f'B{r}'], t[f'D{r}'], t[f'E{r}'], t[f'F{r}'], t[f'G{r}'] = x
    dv = DataValidation(type='list', formula1=f"='庫存總表'!$A${I0}:$A${I1}", allow_blank=True)
    dv.showErrorMessage = False
    t.add_data_validation(dv)
    dv.add(f'B{T0}:B{T1}')
    t.freeze_panes = 'A5'
    page(t)
    guide(wb, '庫存管理表範本', [
        '在「庫存總表」的淺黃色欄位建立品項：品號、品名、規格、單位、單位成本、期初庫存、安全庫存。',
        '每次進貨或出貨，到「進出貨明細」新增一列：日期、品號（下拉選單）、入庫或出庫數量。',
        '「庫存總表」會自動算出累計入庫、累計出庫、現有庫存與庫存金額。',
        '現有庫存低於安全庫存時狀態顯示「需補貨」，小於等於 0 顯示「缺貨」，上方會統計需補貨的品項數。',
        '品號請用文字格式（例如 A001），並且不要重複。',
        '可管理 100 個品項、1,000 筆進出貨；不夠用時，選取最後幾列向下拖曳複製即可。'])
    wb.save(os.path.join(OUT, 'inventory-tracker.xlsx'))


# ------------------------------------------------------------------ 2027 行事曆
HOL = {(1, 1): '開國紀念日', (2, 4): '小年夜', (2, 5): '除夕', (2, 6): '春節', (2, 7): '春節', (2, 8): '春節',
       (2, 9): '春節補假', (2, 10): '春節補假', (2, 28): '和平紀念日', (3, 1): '和平紀念日補假',
       (4, 4): '兒童節', (4, 5): '清明節', (4, 6): '兒童節補假', (4, 30): '勞動節補假', (5, 1): '勞動節',
       (6, 9): '端午節', (9, 15): '中秋節', (9, 28): '教師節', (10, 10): '國慶日', (10, 11): '國慶日補假',
       (10, 25): '臺灣光復節', (12, 24): '行憲紀念日補假', (12, 25): '行憲紀念日', (12, 31): '元旦補假（117 年）'}
WD = ['日', '一', '二', '三', '四', '五', '六']
YEAR = 2027


def cal2027():
    # 自我檢查：放假日總數應為 121 天（人事行政總處公告）
    off = sum(1 for d in range(365)
              if (lambda x: x.weekday() >= 5 or (x.month, x.day) in HOL)(dt.date(YEAR, 1, 1) + dt.timedelta(d)))
    assert off == 121, off
    cal = calendar.Calendar(firstweekday=6)
    wb = Workbook()
    ws = wb.active
    ws.title = '2027 年曆'
    ws.sheet_view.showGridLines = False
    for c in range(1, 24):
        ws.column_dimensions[L(c)].width = 2 if c % 8 == 0 else 4.6
    ws.merge_cells('A1:W1')
    ws['A1'].value = '2027 年（民國 116 年）行事曆'
    ws['A1'].font = font(20, True, BRAND)
    ws['A1'].alignment = CENTER
    ws.row_dimensions[1].height = 38
    ws.merge_cells('A2:W2')
    ws['A2'].value = '紅色＝國定假日與補假　｜　灰藍色＝週六、週日　｜　全年無補班日'
    ws['A2'].font = font(10, color='666666')
    ws['A2'].alignment = CENTER
    for mth in range(1, 13):
        br, bc = 4 + ((mth - 1) // 3) * 9, 1 + ((mth - 1) % 3) * 8
        ws.merge_cells(start_row=br, start_column=bc, end_row=br, end_column=bc + 6)
        t = ws.cell(row=br, column=bc, value=f'{mth} 月')
        t.font, t.fill, t.alignment = font(12, True, 'FFFFFF'), fill(BRAND), CENTER
        for i in range(1, 7):
            ws.cell(row=br, column=bc + i).fill = fill(BRAND)
        for i, w in enumerate(WD):
            h = ws.cell(row=br + 1, column=bc + i, value=w)
            h.font, h.fill, h.alignment = font(9, True, RED if i in (0, 6) else '444444'), fill(BRAND_LT), CENTER
        weeks = cal.monthdayscalendar(YEAR, mth)
        for wi in range(6):
            ws.row_dimensions[br + 2 + wi].height = 19
            for di in range(7):
                day = weeks[wi][di] if wi < len(weeks) else 0
                cell = ws.cell(row=br + 2 + wi, column=bc + di)
                cell.alignment = CENTER
                cell.font = font(10)
                if day:
                    cell.value = day
                    if (mth, day) in HOL:
                        cell.font, cell.fill = font(10, True, RED), fill(RED_LT)
                    elif di in (0, 6):
                        cell.font, cell.fill = font(10, color='5D7B93'), fill(GRAY)
    page(ws, area='A1:W39')

    h = wb.create_sheet('假日一覽')
    h.sheet_view.showGridLines = False
    widths(h, {'A': 14, 'B': 8, 'C': 26, 'D': 3, 'E': 30, 'F': 26, 'G': 8})
    merged(h, 'A1:C1', '2027 年國定假日與補假', font(14, True, BRAND), al=CENTER, border=False)
    for i, x in enumerate(['日期', '星期', '假日']):
        put(h, f'{L(i + 1)}3', x, font(11, True, 'FFFFFF'), BRAND, CENTER)
    for i, ((mth, day), nm) in enumerate(sorted(HOL.items())):
        d = dt.date(YEAR, mth, day)
        put(h, f'A{4 + i}', d, al=CENTER, nf='yyyy/mm/dd')
        put(h, f'B{4 + i}', WD[(d.weekday() + 1) % 7], al=CENTER)
        put(h, f'C{4 + i}', nm)
    merged(h, 'E1:G1', '3 天以上連假（共 9 個）', font(14, True, BRAND), al=CENTER, border=False)
    for i, x in enumerate(['連假', '期間', '天數']):
        put(h, f'{L(5 + i)}3', x, font(11, True, 'FFFFFF'), BRAND, CENTER)
    longs = [('元旦', '1/1（五）–1/3（日）', 3), ('農曆春節', '2/4（四）–2/10（三）', 7), ('和平紀念日', '2/27（六）–3/1（一）', 3),
             ('兒童節及清明節', '4/3（六）–4/6（二）', 4), ('勞動節', '4/30（五）–5/2（日）', 3), ('國慶日', '10/9（六）–10/11（一）', 3),
             ('臺灣光復節', '10/23（六）–10/25（一）', 3), ('行憲紀念日', '12/24（五）–12/26（日）', 3),
             ('跨年（117 年元旦補假）', '12/31（五）–2028/1/2（日）', 3)]
    for i, (a, b, n) in enumerate(longs):
        put(h, f'E{4 + i}', a)
        put(h, f'F{4 + i}', b, al=CENTER)
        put(h, f'G{4 + i}', n, al=CENTER)
    h['E15'].value = '端午節 6/9（三）、中秋節 9/15（三）、教師節 9/28（二）為單日放假。'
    h['E15'].font = font(10, color='666666')
    h['A30'].value = '資料來源：行政院人事行政總處 2026/5/21 公布之「中華民國 116 年政府行政機關辦公日曆表」（全年放假 121 日）。'
    h['A31'].value = '民間企業的放假與出勤，請依勞動基準法及勞動部規定辦理。'
    h['A30'].font = h['A31'].font = font(10, color='666666')

    for mth in range(1, 13):
        m = wb.create_sheet(f'{mth}月')
        m.sheet_view.showGridLines = False
        for c in range(1, 8):
            m.column_dimensions[L(c)].width = 19
        m.merge_cells('A1:G1')
        m['A1'].value = f'2027 年 {mth} 月'
        m['A1'].font = font(20, True, BRAND)
        m['A1'].alignment = CENTER
        m.row_dimensions[1].height = 40
        for i, w in enumerate(WD):
            put(m, f'{L(i + 1)}2', f'星期{w}', font(11, True, 'FFFFFF'), RED if i in (0, 6) else BRAND, CENTER)
        weeks = cal.monthdayscalendar(YEAR, mth)
        for wi in range(6):
            r = 3 + wi
            m.row_dimensions[r].height = 74
            for di in range(7):
                day = weeks[wi][di] if wi < len(weeks) else 0
                cell = m.cell(row=r, column=di + 1)
                cell.border, cell.alignment, cell.font = BOX, TOPLEFT, font(12, True)
                if day:
                    nm = HOL.get((mth, day))
                    cell.value = f'{day}　{nm}' if nm else day
                    if nm:
                        cell.font, cell.fill = font(12, True, RED), fill(RED_LT)
                    elif di in (0, 6):
                        cell.font, cell.fill = font(12, True, '5D7B93'), fill(GRAY)
                else:
                    cell.fill = fill('FAFAFA')
        page(m, landscape=True, area='A1:G8')
    wb.save(os.path.join(OUT, 'calendar-2027.xlsx'))


# ------------------------------------------------------------------ 估價單（材料／工資分列）
def estimate():
    wb = Workbook()
    ws = wb.active
    ws.title = '估價單'
    widths(ws, {'A': 10, 'B': 32, 'C': 8, 'D': 7, 'E': 13, 'F': 13, 'G': 15, 'H': 16})
    ws.row_dimensions[1].height = 40
    merged(ws, 'A1:H1', '估　價　單', font(22, True, BRAND), al=CENTER, border=False)
    ws.row_dimensions[2].height = 26
    merged(ws, 'A2:H2', '範例水電有限公司', font(14, True), INPUT, CENTER)
    merged(ws, 'A3:H3', '統一編號：00000000　｜　電話：02-0000-0000　｜　地址：台北市中正區範例路 1 號', font(10), INPUT, CENTER)

    left = ['客戶名稱', '聯絡人', '聯絡電話', '施工地點']
    left_v = ['範例餐飲有限公司', '王店長', '02-0000-0000', '台北市中正區範例路 2 號 1 樓']
    right = ['估價單號', '估價日期', '有效天數', '估價有效至']
    right_v = ['E-2027-001', dt.date(2027, 1, 11), 15]
    for i in range(4):
        r = 5 + i
        ws.row_dimensions[r].height = 22
        put(ws, f'A{r}', left[i], font(10, True), BRAND_LT, CENTER)
        merged(ws, f'B{r}:D{r}', left_v[i], font(), INPUT)
        put(ws, f'F{r}', right[i], font(10, True), BRAND_LT, CENTER)
        if i < 3:
            merged(ws, f'G{r}:H{r}', right_v[i], font(), INPUT, LEFT, 'yyyy/mm/dd' if i == 1 else None)
        else:
            merged(ws, f'G{r}:H{r}', '=IF(OR(G6="",G7=""),"",G6+G7)', font(), None, LEFT, 'yyyy/mm/dd')

    heads = ['項次', '項目／規格說明', '數量', '單位', '材料單價', '工資單價', '金額', '備註']
    ws.row_dimensions[10].height = 24
    for i, h in enumerate(heads):
        put(ws, f'{L(i + 1)}10', h, font(11, True, 'FFFFFF'), BRAND, CENTER)
    demo = [('廚房水龍頭更換', 2, '組', 1800, 600, '含零件'),
            ('天花板 LED 崁燈安裝', 12, '盞', 350, 200, '色溫 4000K'),
            ('舊燈具拆除及清運', 1, '式', None, 1500, None)]
    first, last = 11, 28
    for r in range(first, last + 1):
        ws.row_dimensions[r].height = 21
        put(ws, f'A{r}', f'=IF(B{r}="","",ROW()-10)', al=CENTER)
        put(ws, f'B{r}', fl=INPUT)
        put(ws, f'C{r}', fl=INPUT, al=CENTER)
        put(ws, f'D{r}', fl=INPUT, al=CENTER)
        put(ws, f'E{r}', fl=INPUT, al=RIGHT, nf='#,##0')
        put(ws, f'F{r}', fl=INPUT, al=RIGHT, nf='#,##0')
        put(ws, f'G{r}', f'=IF(OR(C{r}="",AND(E{r}="",F{r}="")),"",C{r}*(N(E{r})+N(F{r})))', al=RIGHT, nf='#,##0')
        put(ws, f'H{r}', fl=INPUT)
    for i, d in enumerate(demo):
        for col, v in zip('BCDEFH', d):
            if v is not None:
                ws[f'{col}{first + i}'] = v

    rng_c, rng_e, rng_f, rng_g = (f'{c}{first}:{c}{last}' for c in 'CEFG')
    for r in range(29, 37):
        ws.row_dimensions[r].height = 21

    def lab(row, text, strong=False):
        merged(ws, f'E{row}:F{row}', text, font(11 if strong else 10, True, 'FFFFFF' if strong else '222222'),
               BRAND if strong else BRAND_LT, CENTER)

    lab(29, '材料合計')
    put(ws, 'G29', f'=SUMPRODUCT({rng_c},{rng_e})', al=RIGHT, nf='#,##0')
    lab(30, '工資合計')
    put(ws, 'G30', f'=SUMPRODUCT({rng_c},{rng_f})', al=RIGHT, nf='#,##0')
    lab(31, '小計（未稅）')
    put(ws, 'G31', f'=SUM({rng_g})', font(11, True), al=RIGHT, nf='#,##0')
    lab(32, '優惠折讓（－）')
    put(ws, 'G32', 900, font(), INPUT, RIGHT, '#,##0')
    put(ws, 'E33', '營業稅率', font(10, True), BRAND_LT, CENTER)
    put(ws, 'F33', 0.05, font(), INPUT, CENTER, '0%')
    put(ws, 'G33', '=ROUND((G31-N(G32))*N(F33),0)', al=RIGHT, nf='#,##0')
    lab(34, '總計（含稅）', True)
    put(ws, 'G34', '=G31-N(G32)+G33', font(13, True, BRAND), al=RIGHT, nf='"NT$ "#,##0')
    put(ws, 'E35', '訂金比例', font(10, True), BRAND_LT, CENTER)
    put(ws, 'F35', 0.3, font(), INPUT, CENTER, '0%')
    put(ws, 'G35', '=ROUND(G34*N(F35),0)', al=RIGHT, nf='#,##0')
    lab(36, '完工尾款')
    put(ws, 'G36', '=G34-G35', font(11, True, RED), al=RIGHT, nf='#,##0')

    merged(ws, 'A29:D29', '備註／施工說明', font(10, True), BRAND_LT)
    merged(ws, 'A30:D36',
           '1. 本估價單為預估金額，實際費用依現場施作數量結算。\n2. 付款方式：開工前付訂金，完工驗收後付清尾款。\n3. 未列入本單的追加項目，另行估價。',
           font(10), INPUT, TOPLEFT)
    merged(ws, 'A38:D38', '估價人簽章', font(10, True), BRAND_LT, CENTER)
    merged(ws, 'F38:H38', '客戶確認簽章／日期', font(10, True), BRAND_LT, CENTER)
    merged(ws, 'A39:D41')
    merged(ws, 'F39:H41')
    page(ws, area='A1:H41')
    guide(wb, '估價單範本', [
        '在第 2–3 列填入你的公司（店家）名稱、統編、電話與地址。',
        '填寫客戶資料、施工地點、估價單號與估價日期；「估價有效至」會依「有效天數」自動算出。',
        '明細逐列填項目、數量、單位，再分別填「材料單價」與「工資單價」；只有材料或只有工資時，另一欄留白即可。',
        '金額＝數量 ×（材料單價＋工資單價）。材料合計、工資合計與未稅小計會自動加總。',
        '「優惠折讓」填要扣掉的金額，沒有就填 0 或留白；營業稅以折讓後的金額計算，四捨五入到元。',
        '營業稅率預設 5%；只報未稅價時把稅率改成 0% 即可。實際是否加收營業稅，請依你的營業登記與開立發票方式判斷。',
        '稅率依據：加值型及非加值型營業稅法第 10 條（稅率 5%–10%，徵收率由行政院定之），財政部稅務入口網說明目前稅率為 5%。來源：全國法規資料庫、財政部稅務入口網（2026/12 查詢）。',
        '「訂金比例」預設 30%，可自行修改；訂金與完工尾款會自動算出。',
        '明細共 18 列；需要更多列時，在第 28 列上方插入列並向下複製公式。',
        '列印或另存 PDF：版面已設定為 A4 直式、一頁寬。'])
    wb.save(os.path.join(OUT, 'estimate.xlsx'))


# ------------------------------------------------------------------ 收據（一式兩聯、金額自動轉國字大寫）
def receipt():
    import re
    wb = Workbook()
    ws = wb.active
    ws.title = '收據'
    widths(ws, dict({'A': 13, 'J': 16}, **{c: 10 for c in 'BCDEFGHI'}))
    units = ['仟萬', '佰萬', '拾萬', '萬', '仟', '佰', '拾', '元']
    hd = font(10, True)
    wh = font(11, True, 'FFFFFF')
    heights = {1: 32, 2: 19, 3: 19, 4: 24, 5: 24, 6: 22, 7: 22, 8: 22, 9: 22, 10: 22, 11: 24, 12: 19, 13: 28,
               14: 24, 15: 22, 16: 22, 17: 18, 18: 18, 19: 18}
    demo = [('2027 年 1 月份管理費', 1, 2400), ('汽車停車位清潔費（1 月）', 1, 500), ('感應磁扣工本費', 2, 150)]

    def one(o, mirror, label):
        """畫一聯。o＝往下位移的列數；mirror＝True 時，填寫欄全部改成帶入第一聯的公式。"""
        def cell(rng, value=None, f=None, fl=None, al=None, nf=None, border=True):
            rng = re.sub(r'\d+', lambda m: str(int(m.group()) + o), rng)
            return (merged if ':' in rng else put)(ws, rng, value, f, fl, al, nf, border)

        def inp(rng, value=None, al=None, nf=None, f=None):
            src = rng.split(':')[0]
            if mirror:
                return cell(rng, f'=IF({src}="","",{src})', f, None, al, nf)
            return cell(rng, value, f, INPUT, al, nf)

        for r, h in heights.items():
            ws.row_dimensions[r + o].height = h
        cell('A1:J1', '收　　據', font(22, True, BRAND), al=CENTER, border=False)
        cell('A2:E3', label, font(10, True, '666666'), al=LEFT, border=False)
        cell('G2:H2', '收據編號', hd, BRAND_LT, CENTER)
        inp('I2:J2', 'R-2027-001', CENTER)
        cell('G3:H3', '開立日期', hd, BRAND_LT, CENTER)
        inp('I3:J3', dt.date(2027, 1, 15), CENTER, 'yyyy/mm/dd')
        cell('A4', '茲收到', hd, BRAND_LT, CENTER)
        inp('B4:J4', '王小明（A 棟 3 樓）', f=font(12, True))
        cell('A5', '付款人統編', hd, BRAND_LT, CENTER)
        inp('B5:E5')
        cell('F5:G5', '收款方式', hd, BRAND_LT, CENTER)
        inp('H5:J5', '現金', CENTER)
        cell('A6', '項次', wh, BRAND, CENTER)
        cell('B6:F6', '收款項目／事由', wh, BRAND, CENTER)
        cell('G6', '數量', wh, BRAND, CENTER)
        cell('H6:I6', '單價', wh, BRAND, CENTER)
        cell('J6', '金額', wh, BRAND, CENTER)
        for i in range(4):
            r = 7 + i
            a = r + o
            d = demo[i] if i < len(demo) else (None, None, None)
            cell(f'A{r}', f'=IF(B{a}="","",ROW()-{6 + o})', al=CENTER)
            inp(f'B{r}:F{r}', d[0])
            inp(f'G{r}', d[1], CENTER)
            inp(f'H{r}:I{r}', d[2], RIGHT, '#,##0')
            cell(f'J{r}', f'=IF(OR(G{a}="",H{a}=""),"",G{a}*H{a})', al=RIGHT, nf='#,##0')
        t = f'$J${11 + o}'
        cell('A11:I11', '合計（新台幣）　', hd, BRAND_LT, RIGHT)
        cell('J11', f'=ROUND(SUM(J{7 + o}:J{10 + o}),0)', font(13, True, BRAND), al=RIGHT, nf='"NT$ "#,##0')
        cell('A12:A13', '金額大寫\n（新台幣）', hd, BRAND_LT, CENTER)
        for i, u in enumerate(units):
            c = 'BCDEFGHI'[i]
            cell(f'{c}12', u, font(9, True), BRAND_LT, CENTER)
            cell(f'{c}13',
                 f'=IF(OR({t}<0,{t}>99999999),"－",MID("零壹貳參肆伍陸柒捌玖",MOD(INT({t}/10^{7 - i}),10)+1,1))',
                 font(15, True), al=CENTER)
        cell('J12:J13', '整', font(13, True), al=CENTER)
        cell('A14', '備註', hd, BRAND_LT, CENTER)
        inp('B14:J14', '現金收訖')
        cell('A15', '收款單位', hd, BRAND_LT, CENTER)
        inp('B15:F15', '範例社區管理委員會')
        cell('G15:H15', '統一編號', hd, BRAND_LT, CENTER)
        inp('I15:J15', '00000000', CENTER)
        cell('A16', '地　　址', hd, BRAND_LT, CENTER)
        inp('B16:F16', '台北市中正區範例路 1 號')
        cell('G16:H16', '電　　話', hd, BRAND_LT, CENTER)
        inp('I16:J16', '02-0000-0000', CENTER)
        cell('A17:A19', '經手人', hd, BRAND_LT, CENTER)
        inp('B17:D19', '陳小華', CENTER)
        cell('E17:F19', '收款單位\n簽　　章', hd, BRAND_LT, CENTER)
        cell('G17:J19')

    one(0, False, '第一聯　收執聯（交付款人收執）')
    for c in ws['A20:J20'][0]:
        c.border = Border(bottom=Side(style='dashed', color='888888'))
    ws.row_dimensions[20].height = 10
    ws.row_dimensions[21].height = 16
    merged(ws, 'A21:J21', '請沿虛線裁開：上半張第一聯交給付款人，下半張第二聯自行留存', font(9, color='888888'), al=CENTER, border=False)
    ws.row_dimensions[22].height = 6
    one(22, True, '第二聯　存根聯（開立人留存，內容自動帶入）')
    dv = DataValidation(type='list', formula1='"現金,匯款,支票,信用卡,其他"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add('H5')
    page(ws, area='A1:J41')
    ws.page_setup.fitToHeight = 1
    guide(wb, '收據範本', [
        '只要填上半張（第一聯）的淺黃色格子；下半張（第二聯存根聯）會自動帶入相同內容，不用重填。',
        '填收據編號、開立日期、付款人（茲收到）與收款方式（下拉選單）；付款人統編沒有可留白。',
        '在明細填收款項目、數量與單價，金額與合計會自動計算（最多 4 項，合計四捨五入到元）。',
        '「金額大寫」會依合計自動換成國字大寫（壹、貳、參…）；沒用到的高位數自動補「零」，避免事後被加寫。',
        '大寫欄位最高到仟萬位（99,999,999 元），超過時會顯示「－」。',
        '把收款單位、統編、地址、電話與經手人改成你的資料；列印後沿虛線裁開，簽章後把第一聯交給付款人。',
        '收據不是統一發票：應開立統一發票的營業人仍須依規定開立發票；小規模營業人等得掣發普通收據（加值型及非加值型營業稅法第 32 條）。',
        '提醒：依印花稅法第 5、7 條，銀錢收據每件按金額千分之四，由立據人貼印花稅票；兼具營業發票性質者不在課徵範圍。',
        '是否需要貼印花、有無免稅規定，請向所在地的地方稅稽徵機關確認。法條來源：全國法規資料庫 law.moj.gov.tw（2026/12 查詢）。',
        '列印或另存 PDF：版面已設定為 A4 直式一頁（上下兩聯）。'])
    wb.save(os.path.join(OUT, 'receipt.xlsx'))


if __name__ == '__main__':
    bill('quote')
    bill('pay')
    shift()
    ledger()
    inventory()
    cal2027()
    estimate()
    receipt()
    print('done', sorted(os.listdir(OUT)))
