import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L

def fix(s):
    return str(s).replace('ي', 'ی').replace('ك', 'ک').strip()

def students(fn):
    ws = openpyxl.load_workbook(fn).active
    out = []
    for r in ws.iter_rows(min_row=3, max_col=3, values_only=True):
        if r[0]:
            out.append((str(r[0]).strip(), fix(r[1]), fix(r[2])))
    return out

FONT = 'Vazirmatn'
thin = Side(style='thin', color='BFBFBF')
border = Border(left=thin, right=thin, top=thin, bottom=thin)
center = Alignment(horizontal='center', vertical='center', readingOrder=2)
palette = ['2E75B6', '548235', 'BF8F00', 'C55A11', '7030A0', '00838F']
light = ['DDEBF7', 'E2EFDA', 'FFF2CC', 'FCE4D6', 'EAD9F5', 'D9F2F4']
PROJ, PROJ_L = 'C00000', 'F8D7DA'

def fill(c): return PatternFill('solid', start_color=c, end_color=c)

def build(name, title):
    data = students(f'{name}.xlsx')
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'نمرات'
    ws.sheet_view.rightToLeft = True
    ws.sheet_view.showGridLines = False

    hw_cols = ['نمره سوالات تئوری', 'نمره ارسال کد', 'نمره ارائه کد', 'نمره امتیازی / تأخیر']
    pr_cols = hw_cols[1:]
    # groups: (title, subcols, dark, light)
    groups = [(f'تمرین {i}', hw_cols, palette[i-1], light[i-1]) for i in range(1, 7)]
    groups.append(('پروژه نهایی', pr_cols, PROJ, PROJ_L))

    ncols_id = 4
    last = ncols_id + sum(len(g[1]) + 1 for g in groups) + 1

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last)
    c = ws.cell(1, 1, f'کاربرگ نمرات درس {title}')
    c.font = Font(name=FONT, size=18, bold=True, color='FFFFFF')
    c.fill = fill('1F3864'); c.alignment = center
    ws.row_dimensions[1].height = 38

    for i, h in enumerate(['ردیف', 'شماره دانشجویی', 'نام', 'نام خانوادگی'], 1):
        ws.merge_cells(start_row=2, start_column=i, end_row=3, end_column=i)
        c = ws.cell(2, i, h)
        c.font = Font(name=FONT, bold=True, color='FFFFFF', size=11)
        c.fill = fill('404040'); c.alignment = center
        ws.cell(3, i).fill = fill('404040')

    col = ncols_id + 1
    total_cells_cols = []
    group_ranges = []
    for gt, subs, dark, lt in groups:
        n = len(subs) + 1
        ws.merge_cells(start_row=2, start_column=col, end_row=2, end_column=col + n - 1)
        c = ws.cell(2, col, gt)
        c.font = Font(name=FONT, bold=True, color='FFFFFF', size=12)
        c.fill = fill(dark); c.alignment = center
        for j, s in enumerate(subs + ['جمع']):
            c = ws.cell(3, col + j, s)
            c.font = Font(name=FONT, bold=True, size=10, color='FFFFFF' if j == len(subs) else '000000')
            c.fill = fill(dark if j == len(subs) else lt)
            c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True, readingOrder=2)
            ws.column_dimensions[L(col + j)].width = 14 if j < len(subs) else 10
        group_ranges.append((col, col + len(subs) - 1, dark, lt))
        total_cells_cols.append(col + len(subs))
        col += n
    ws.merge_cells(start_row=2, start_column=col, end_row=3, end_column=col)
    c = ws.cell(2, col, 'جمع کل')
    c.font = Font(name=FONT, bold=True, color='000000', size=12)
    c.fill = fill('FFC000'); c.alignment = center
    ws.cell(3, col).fill = fill('FFC000')
    ws.column_dimensions[L(col)].width = 12
    ws.row_dimensions[2].height = 24
    ws.row_dimensions[3].height = 44

    r0 = 4
    for k, (sid, fn_, ln) in enumerate(data):
        r = r0 + k
        zebra = 'F7F7F7' if k % 2 else 'FFFFFF'
        for i, v in enumerate([k + 1, sid, fn_, ln], 1):
            c = ws.cell(r, i, v)
            c.font = Font(name=FONT, size=11, bold=(i == 4))
            c.fill = fill(zebra); c.border = border
            c.alignment = center if i < 3 else Alignment(horizontal='right', vertical='center', readingOrder=2)
        for (a, b, dark, lt), tcol in zip(group_ranges, total_cells_cols):
            for cc in range(a, b + 1):
                c = ws.cell(r, cc)
                c.fill = fill(zebra); c.border = border; c.alignment = center
                c.number_format = '0.0#'
                c.font = Font(name=FONT, size=11)
            t = ws.cell(r, tcol, f'=SUM({L(a)}{r}:{L(b)}{r})')
            t.fill = fill(lt); t.border = border; t.alignment = center
            t.font = Font(name=FONT, bold=True, size=11); t.number_format = '0.0#'
        g = ws.cell(r, last, '=' + '+'.join(f'{L(t)}{r}' for t in total_cells_cols))
        g.fill = fill('FFE699'); g.border = border; g.alignment = center
        g.font = Font(name=FONT, bold=True, size=12); g.number_format = '0.0#'
        ws.row_dimensions[r].height = 22

    from openpyxl.worksheet.datavalidation import DataValidation
    dv = DataValidation(type='decimal', operator='between', formula1='0', formula2='100', allow_blank=True,
                        showErrorMessage=True, errorTitle='نمره نامعتبر', error='نمره باید بین ۰ تا ۱۰۰ باشد.',
                        showInputMessage=True, promptTitle='نمره', prompt='عددی بین ۰ تا ۱۰۰')
    ws.add_data_validation(dv)
    for a, b, _, _ in group_ranges:
        dv.add(f'{L(a)}{r0}:{L(b)}{r0+len(data)-1}')
    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = 17
    ws.column_dimensions['C'].width = 15
    ws.column_dimensions['D'].width = 22
    ws.freeze_panes = ws.cell(r0, ncols_id + 1)
    end = r0 + len(data) - 1
    ws.auto_filter.ref = f'A3:{L(last)}{end}'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)

    # notes sheet
    ns = wb.create_sheet('راهنما')
    ns.sheet_view.rightToLeft = True
    notes = ['راهنمای استفاده',
             'نمرات را در سلول‌های مربوط به هر تمرین وارد کنید؛ ستون «جمع» و «جمع کل» به‌صورت خودکار محاسبه می‌شود.',
             'هر نمره باید بین ۰ تا ۱۰۰ باشد (حداقل ۰ و حداکثر ۱۰۰)؛ مقدار خارج از این بازه پذیرفته نمی‌شود.',
             'پروژه نهایی بخش سوالات تئوری ندارد.']
    for i, t in enumerate(notes, 1):
        c = ns.cell(i, 1, t)
        c.font = Font(name=FONT, size=14 if i == 1 else 12, bold=(i == 1))
        c.alignment = Alignment(horizontal='right', readingOrder=2)
    ns.column_dimensions['A'].width = 100
    wb.save(f'{name}_scoresheet.xlsx')

build('ML', 'یادگیری ماشین')
build('RL', 'یادگیری تقویتی')
