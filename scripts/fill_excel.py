#!/usr/bin/env python3
"""预算结算表填写 - 便携版。用法见 --help"""
import openpyxl, os, shutil, sys, json, argparse
from datetime import datetime
from openpyxl.styles import Alignment, Border, Side, Font
from openpyxl.drawing.image import Image as XLImage

# ── Fonts ──
F12  = Font(name='宋体', size=12, bold=False)
F11  = Font(name='宋体', size=11, bold=False)
FB16 = Font(name='宋体', size=16, bold=True)
FB12 = Font(name='宋体', size=12, bold=True)
FB13 = Font(name='宋体', size=13, bold=True)

# ── Borders ──
B_ALL  = Border(left=Side('thin'), right=Side('thin'), top=Side('thin'), bottom=Side('thin'))
B_TOP  = Border(top=Side('thin'))
B_NONE = Border()

# ── Alignment ──
AL = Alignment(horizontal='left', vertical='center')


# ── Cell helpers ──
def _wc(ws, r, c, val, font=F12, border=B_ALL, align=AL):
    try:
        cell = ws.cell(row=r, column=c)
        cell.value = val
        cell.font = font
        cell.border = border
        cell.alignment = align
    except Exception:
        pass


def _wci(ws, r, c, val='', font=F11, border=B_ALL, align=AL):
    """Inner cell inside merged areas — F11 font"""
    _wc(ws, r, c, val, font, border, align)


def _sm(ws, rng):
    """Safe merge: unmerge first then re-merge"""
    try:
        ws.unmerge_cells(rng)
    except Exception:
        pass
    ws.merge_cells(rng)


# ── Main fill logic ──
def fill_from_data(tmpl_path, out_path, services, parts,
                   photo_paths=None, company_info=None):
    """
    services: list of (name, price, discount)
    parts:    list of (name, code, qty, price, discount)
    company_info: dict with keys: name, phone, address, bank, account,
                  reviewer, cashier, manager  (optional overrides)
    """
    ci = company_info or {}
    S = 8  # first data row

    shutil.copy(tmpl_path, out_path)
    wb = openpyxl.load_workbook(out_path)
    n_svc, n_prts = len(services), len(parts)

    # ═══════════════ BUDGET ═══════════════
    ws = wb[wb.sheetnames[0]]

    # 1) Unmerge row 7+, then clear all
    for mc_str in list(ws.merged_cells.ranges):
        try:
            _, min_r, _, _ = openpyxl.utils.range_boundaries(str(mc_str))
            if min_r >= 7:
                ws.unmerge_cells(str(mc_str))
        except Exception:
            pass
    max_r = ws.max_row
    for r in range(7, max_r + 1):
        for c in range(1, 11):
            try:
                c0 = ws.cell(row=r, column=c)
                c0.value = None
                c0.number_format = 'General'
                c0.border = Border()
            except Exception:
                pass

    # ── Service header ──
    _wc(ws, 7, 1, '序号')
    _wc(ws, 7, 2, '报修项目')
    _wc(ws, 7, 7, '工时费（元）')
    _wc(ws, 7, 10, '备  注')
    _sm(ws, 'B7:F7')
    _sm(ws, 'G7:I7')
    ws.row_dimensions[7].height = 19.5

    for i, s in enumerate(services):
        r = S + i
        _wc(ws, r, 1, i + 1)
        _wc(ws, r, 2, s[0])
        _wc(ws, r, 7, s[1])
        _wc(ws, r, 10, '', F12, B_ALL)
        _sm(ws, f'B{r}:F{r}')
        _sm(ws, f'G{r}:I{r}')
        ws.row_dimensions[r].height = 19.5
        for cc in range(3, 7):
            _wci(ws, r, cc)
        for cc in range(8, 10):
            _wci(ws, r, cc)

    svc_sub = S + n_svc
    _wc(ws, svc_sub, 1, '工时费小计：')
    _wc(ws, svc_sub, 7, f'=SUM(G{S}:G{S + n_svc - 1})')
    _wc(ws, svc_sub, 10, '')
    _sm(ws, f'A{svc_sub}:F{svc_sub}')
    _sm(ws, f'G{svc_sub}:I{svc_sub}')
    ws.row_dimensions[svc_sub].height = 19.5
    for cc in range(3, 7):
        _wci(ws, svc_sub, cc)
    for cc in range(8, 10):
        _wci(ws, svc_sub, cc)

    ph = svc_sub + 1
    _wc(ws, ph, 1, '序号')
    _wc(ws, ph, 2, '材料项目')
    _wc(ws, ph, 6, '单位')
    _wc(ws, ph, 7, '数量')
    _wc(ws, ph, 8, '单价')
    _wc(ws, ph, 9, '金额（元）')
    _wc(ws, ph, 10, '备注')
    _sm(ws, f'B{ph}:E{ph}')
    ws.row_dimensions[ph].height = 19.5

    pr = ph + 1
    for i, p in enumerate(parts):
        r = pr + i
        _wc(ws, r, 1, i + 1)
        _wc(ws, r, 2, p[0])
        _wc(ws, r, 6, '件')
        _wc(ws, r, 7, p[2])
        _wc(ws, r, 8, p[3])
        _wc(ws, r, 9, p[2] * p[3])
        _wc(ws, r, 10, '')
        _sm(ws, f'B{r}:E{r}')
        ws.row_dimensions[r].height = 19.5

    psr = pr + n_prts
    _wc(ws, psr, 1, '材料费小计：')
    _wc(ws, psr, 7, f'=SUM(I{pr}:I{pr + n_prts - 1})')
    _wc(ws, psr, 10, '')
    _sm(ws, f'A{psr}:F{psr}')
    _sm(ws, f'G{psr}:I{psr}')
    ws.row_dimensions[psr].height = 19.5
    for cc in range(3, 7):
        _wci(ws, psr, cc)
    for cc in range(8, 10):
        _wci(ws, psr, cc)

    # ── Grand total ──
    gt = psr + 1
    _wc(ws, gt, 1, '工时费配件费合计', FB12)
    _wc(ws, gt, 8, f'=G{svc_sub}+G{psr}', FB16)
    for cc in range(2, 8):
        _wci(ws, gt, cc)
    for cc in (9, 10):
        _wci(ws, gt, cc)
    _sm(ws, f'A{gt}:G{gt}')
    _sm(ws, f'H{gt}:J{gt}')
    ws.row_dimensions[gt].height = 36.75

    # ── Footer ──
    ft = gt + 1
    _wc(ws, ft, 1, '司机签名')
    _wci(ws, ft, 2)
    c_sig = ws.cell(row=ft, column=6)
    c_sig.value = '材料股负责人签名'
    c_sig.font = F12
    c_sig.border = B_ALL
    c_sig.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    for cc in (3, 4, 5):
        _wci(ws, ft, cc)
    for cc in (7, 8, 9, 10):
        _wci(ws, ft, cc)
    _sm(ws, f'A{ft}:B{ft}')
    _sm(ws, f'C{ft}:E{ft}')
    _sm(ws, f'F{ft}:G{ft}')
    _sm(ws, f'H{ft}:J{ft}')
    ws.row_dimensions[ft].height = 36.75

    _wc(ws, ft + 1, 1, '分管领导签名')
    _wci(ws, ft + 1, 2)
    for cc in range(3, 11):
        _wci(ws, ft + 1, cc)
    _sm(ws, f'A{ft + 1}:B{ft + 1}')
    _sm(ws, f'C{ft + 1}:J{ft + 1}')
    ws.row_dimensions[ft + 1].height = 36.75

    # 报价单位 (B_TOP), 电话+日期 (B_NONE)
    company = ci.get('name', '韶关市外经汽车修理厂')
    phone   = ci.get('phone', '13360913318')

    _wc(ws, ft + 2, 1, '报价单位：', F12, B_TOP)
    _wc(ws, ft + 2, 7, company, F12, B_TOP)
    for cc in range(2, 7):
        _wci(ws, ft + 2, cc, '', F11, B_TOP)
    for cc in range(8, 11):
        _wci(ws, ft + 2, cc, '', F11, B_TOP)
    _sm(ws, f'A{ft + 2}:F{ft + 2}')
    _sm(ws, f'G{ft + 2}:J{ft + 2}')
    ws.row_dimensions[ft + 2].height = 18.0

    for idx, (lbl, val) in enumerate([
        ('联系电话：', phone),
        ('日    期：', datetime.now().strftime('%Y-%m-%d'))
    ]):
        rr = ft + 3 + idx
        _wc(ws, rr, 1, lbl, F12, B_NONE)
        _wc(ws, rr, 7, val, F12, B_NONE)
        _sm(ws, f'A{rr}:F{rr}')
        _sm(ws, f'G{rr}:J{rr}')
        ws.row_dimensions[rr].height = 18.0

    # ── Finalize budget ──
    last_row = ft + 4
    if ws.max_row > last_row:
        ws.delete_rows(last_row + 1, ws.max_row - last_row)
    ws.oddFooter.center.text = '第 &P 页，共 &N 页'
    ws.print_area = f'A1:J{last_row}'

    # ═══════════════ SETTLE ═══════════════
    ws2 = wb[wb.sheetnames[1]]

    for mc_str in list(ws2.merged_cells.ranges):
        try:
            _, min_r, _, _ = openpyxl.utils.range_boundaries(str(mc_str))
            if min_r >= 7:
                ws2.unmerge_cells(str(mc_str))
        except Exception:
            pass
    max_r2 = ws2.max_row
    for r in range(7, max_r2 + 1):
        for c in range(1, 13):
            try:
                c0 = ws2.cell(row=r, column=c)
                c0.value = None
                c0.number_format = 'General'
                c0.border = Border()
            except Exception:
                pass

    _wc(ws2, 7, 1, '序    号')
    _wc(ws2, 7, 2, '项目类别')
    _wc(ws2, 7, 3, '作业项目名称')
    _wc(ws2, 7, 9, '维修班组')
    _wc(ws2, 7, 10, '工时费')
    _wc(ws2, 7, 11, '折扣率')
    _sm(ws2, 'C7:H7')
    ws2.row_dimensions[7].height = 18.75

    for i, s in enumerate(services):
        r = S + i
        rate = 1 - s[2] / 10
        _wc(ws2, r, 1, i + 1)
        _wc(ws2, r, 2, '维修')
        _wc(ws2, r, 3, s[0])
        _wc(ws2, r, 9, '机电')
        _wc(ws2, r, 10, s[1])
        _wc(ws2, r, 11, rate)
        _sm(ws2, f'C{r}:H{r}')
        ws2.row_dimensions[r].height = 18.75

    svc_sub2 = S + n_svc
    _wc(ws2, svc_sub2, 1, '工时费小计：', F12)
    _wc(ws2, svc_sub2, 2, f'=SUM(J{S}:J{S + n_svc - 1})', F12)
    _wc(ws2, svc_sub2, 4, '工时费折扣：', F12)
    _wc(ws2, svc_sub2, 6,
        f'=SUMPRODUCT(J{S}:J{S + n_svc - 1},K{S}:K{S + n_svc - 1})', F12)
    _wc(ws2, svc_sub2, 8, '实  收：', F12)
    _wc(ws2, svc_sub2, 10, f'=B{svc_sub2}-F{svc_sub2}', F12)
    _sm(ws2, f'D{svc_sub2}:E{svc_sub2}')
    _sm(ws2, f'F{svc_sub2}:G{svc_sub2}')
    _sm(ws2, f'H{svc_sub2}:I{svc_sub2}')
    _sm(ws2, f'J{svc_sub2}:K{svc_sub2}')
    ws2.row_dimensions[svc_sub2].height = 18.75

    ph2 = svc_sub2 + 1
    _wc(ws2, ph2, 1, '序号')
    _wc(ws2, ph2, 2, '项目类别')
    _wc(ws2, ph2, 3, '配件编号')
    _wc(ws2, ph2, 4, '配件名称')
    _wc(ws2, ph2, 7, '单位')
    _wc(ws2, ph2, 8, '数量')
    _wc(ws2, ph2, 9, '单价')
    _wc(ws2, ph2, 10, '金额')
    _wc(ws2, ph2, 11, '折扣率')
    _sm(ws2, f'D{ph2}:F{ph2}')
    ws2.row_dimensions[ph2].height = 18.75

    pr2 = ph2 + 1
    for i, p in enumerate(parts):
        r = pr2 + i
        rate2 = 1 - p[4] / 10
        _wc(ws2, r, 1, i + 1)
        _wc(ws2, r, 2, '配件')
        _wc(ws2, r, 3, p[1])
        _wc(ws2, r, 4, p[0])
        _wc(ws2, r, 7, '件')
        _wc(ws2, r, 8, p[2])
        _wc(ws2, r, 9, p[3])
        _wc(ws2, r, 10, p[2] * p[3])
        _wc(ws2, r, 11, rate2)
        _sm(ws2, f'D{r}:F{r}')
        ws2.row_dimensions[r].height = 18.75

    psr2 = pr2 + n_prts
    _wc(ws2, psr2, 1, '材料费小计：')
    _wc(ws2, psr2, 2, f'=SUM(J{pr2}:J{pr2 + n_prts - 1})')
    _wc(ws2, psr2, 4, '材料费折扣：')
    _wc(ws2, psr2, 6,
        f'=SUMPRODUCT(J{pr2}:J{pr2 + n_prts - 1},K{pr2}:K{pr2 + n_prts - 1})')
    _wc(ws2, psr2, 8, '实收：')
    _wc(ws2, psr2, 10, f'=B{psr2}-F{psr2}')
    _sm(ws2, f'D{psr2}:E{psr2}')
    _sm(ws2, f'F{psr2}:G{psr2}')
    _sm(ws2, f'H{psr2}:I{psr2}')
    _sm(ws2, f'J{psr2}:K{psr2}')
    ws2.row_dimensions[psr2].height = 18.75

    gt2 = psr2 + 1
    _wc(ws2, gt2, 1, '折前工料合计：', F12)
    _wc(ws2, gt2, 3, f'=B{psr2}+B{svc_sub2}', F12)
    _wc(ws2, gt2, 8, '折后工料合计：', F12)
    _wc(ws2, gt2, 10, f'=J{svc_sub2}+J{psr2}', F12)
    _sm(ws2, f'A{gt2}:B{gt2}')
    _sm(ws2, f'C{gt2}:G{gt2}')
    _sm(ws2, f'H{gt2}:I{gt2}')
    _sm(ws2, f'J{gt2}:K{gt2}')
    ws2.row_dimensions[gt2].height = 18.75

    cap = gt2 + 1
    jr = f'J{gt2}'
    cf = ('=SUBSTITUTE(SUBSTITUTE(TEXT(INT(' + jr + '),"[DBNum2][$-804]G/通用格式元"'
          '&IF(INT(' + jr + ')=' + jr + ',"整",""))'
          '&TEXT(MID(' + jr + ',FIND(".",' + jr + '&".0")+1,1),"[DBNum2][$-804]G/通用格式角")'
          '&TEXT(MID(' + jr + ',FIND(".",' + jr + '&".0")+2,1),"[DBNum2][$-804]G/通用格式分"),'
          '"零角","零"),"零分","")')
    _wc(ws2, cap, 1, '实收合计（大写）：')
    _wc(ws2, cap, 3, cf, FB13)
    _wc(ws2, cap, 8, '实收合计：')
    _wc(ws2, cap, 10, f'=J{svc_sub2}+J{psr2}', FB13)
    _sm(ws2, f'C{cap}:G{cap}')
    _sm(ws2, f'J{cap}:K{cap}')
    _sm(ws2, f'H{cap}:I{cap}')
    ws2.row_dimensions[cap].height = 37.5

    # ── Settle footer ──
    f2 = cap + 1
    _wc(ws2, f2, 1, '建议维修：')
    for cc in range(2, 12):
        _wc(ws2, f2, cc, '', F12, B_ALL)
    _sm(ws2, f'B{f2}:K{f2}')
    ws2.row_dimensions[f2].height = 16.5

    _wc(ws2, f2 + 1, 1, '保养提示：')
    for cc in range(2, 12):
        _wc(ws2, f2 + 1, cc, '', F12, B_ALL)
    _sm(ws2, f'B{f2 + 1}:K{f2 + 1}')
    ws2.row_dimensions[f2 + 1].height = 16.5

    _wc(ws2, f2 + 2, 1, '注意事项：')
    _wc(ws2, f2 + 2, 2, '1.经本人验收车辆合格，并同意支付表中所列的维修费和配件费')
    _sm(ws2, f'B{f2 + 2}:K{f2 + 2}')
    ws2.row_dimensions[f2 + 2].height = 16.5

    _wc(ws2, f2 + 3, 2, '2.外带配件出现质量问题我厂概不负责')
    _sm(ws2, f'B{f2 + 3}:K{f2 + 3}')
    ws2.row_dimensions[f2 + 3].height = 16.5

    for cc in range(1, 12):
        _wc(ws2, f2 + 4, cc, '', F12, B_ALL)
    _wc(ws2, f2 + 4, 1, '车主或授权人签署：')
    _wc(ws2, f2 + 4, 8, '打印日期')
    _wc(ws2, f2 + 4, 10, datetime.now().strftime('%Y/%m/%d'))
    _sm(ws2, f'A{f2 + 4}:B{f2 + 4}')
    _sm(ws2, f'C{f2 + 4}:G{f2 + 4}')
    _sm(ws2, f'H{f2 + 4}:I{f2 + 4}')
    _sm(ws2, f'J{f2 + 4}:K{f2 + 4}')
    try:
        ws2.unmerge_cells(f'C{f2 + 4}:G{f2 + 4}')
    except Exception:
        pass
    thick_b = Border(left=Side('medium'), right=Side('medium'),
                     top=Side('medium'), bottom=Side('medium'))
    for cc in range(3, 8):
        _wc(ws2, f2 + 4, cc, '', F12, thick_b)
    _sm(ws2, f'C{f2 + 4}:G{f2 + 4}')
    ws2.row_dimensions[f2 + 4].height = 40.5

    reviewer = ci.get('reviewer', '王俊杰')
    cashier  = ci.get('cashier', '雷英')

    _wc(ws2, f2 + 5, 1, '电话：', F12, B_NONE)
    _wc(ws2, f2 + 5, 2, phone, F12, B_NONE)
    _wc(ws2, f2 + 5, 6, '完审：', F12, B_NONE)
    _wc(ws2, f2 + 5, 7, reviewer, F12, B_NONE)
    _wc(ws2, f2 + 5, 8, '结算：', F12, B_NONE)
    _wc(ws2, f2 + 5, 9, cashier, F12, B_NONE)
    _wc(ws2, f2 + 5, 10, '收银：', F12, B_NONE)
    _sm(ws2, f'B{f2 + 5}:E{f2 + 5}')
    ws2.row_dimensions[f2 + 5].height = 18.0

    address = ci.get('address', '韶关市武江区沙洲路30号')
    _wc(ws2, f2 + 6, 1, f'地址：{address}', F12, B_NONE)
    _sm(ws2, f'A{f2 + 6}:K{f2 + 6}')
    ws2.row_dimensions[f2 + 6].height = 18.0

    bank    = ci.get('bank', '建设银行韶关市分行')
    account = ci.get('account', '44001620738050013163')
    _wc(ws2, f2 + 7, 1, '户名：' + company, F12, B_NONE)
    _wc(ws2, f2 + 7, 4, '开户行：', F12, B_NONE)
    _wc(ws2, f2 + 7, 5, bank, F12, B_NONE)
    _wc(ws2, f2 + 7, 8, '账号：', F12, B_NONE)
    _wc(ws2, f2 + 7, 9, account, F12, B_NONE)
    _sm(ws2, f'E{f2 + 7}:G{f2 + 7}')
    _sm(ws2, f'I{f2 + 7}:K{f2 + 7}')
    ws2.row_dimensions[f2 + 7].height = 18.0

    settle_last = f2 + 7
    if ws2.max_row > settle_last:
        ws2.delete_rows(settle_last + 1, ws2.max_row - settle_last)
    ws2.oddFooter.center.text = '第 &P 页，共 &N 页'
    ws2.print_area = f'A1:K{settle_last}'

    # ═══════════════ PHOTOS ═══════════════
    if photo_paths:
        ws3 = wb[wb.sheetnames[2]]
        for rr in range(5, ws3.max_row + 1):
            for cc in range(1, 3):
                try:
                    ws3.cell(row=rr, column=cc).value = None
                except Exception:
                    pass
        for i, p in enumerate(photo_paths):
            if not os.path.exists(p):
                continue
            img = XLImage(p)
            img.width = 340
            img.height = 416
            col = 'A' if i % 2 == 0 else 'B'
            row = 6 + (i // 2) * 2
            ws3.add_image(img, f'{col}{row}')
            ws3.row_dimensions[row].height = 320
        ws3.oddFooter.center.text = '第 &P 页，共 &N 页'

    wb.save(out_path)
    return True


# ── CLI ──
def _parse_args():
    p = argparse.ArgumentParser(
        description='填写预算结算表 Excel 模板',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog='''\
示例:
  python fill_excel.py 模板.xlsx 输出.xlsx --json data.json
  python fill_excel.py 模板.xlsx 输出.xlsx --json data.json --photos ./照片目录/
  echo '{{"services":[...],"parts":[...]}}' | python fill_excel.py 模板.xlsx 输出.xlsx --stdin

data.json 格式:
  {
    "services": [["名称", 单价, 折扣], ...],
    "parts":    [["名称", "编码", 数量, 单价, 折扣], ...],
    "company":  {"name":"公司名","phone":"电话","address":"地址",...}  // 可选
  }
'''
    )
    p.add_argument('template', help='模板 xlsx 路径')
    p.add_argument('output', help='输出 xlsx 路径')
    p.add_argument('--json', help='包含 services/parts 的 JSON 文件')
    p.add_argument('--stdin', action='store_true', help='从 stdin 读取 JSON')
    p.add_argument('--photos', help='照片目录路径')
    return p.parse_args()


def main():
    args = _parse_args()

    if args.stdin:
        data = json.load(sys.stdin)
    elif args.json:
        with open(args.json, 'r', encoding='utf-8') as f:
            data = json.load(f)
    else:
        print('错误: 需要 --json 或 --stdin', file=sys.stderr)
        sys.exit(1)

    svc_raw = data['services']
    prt_raw = data.get('parts', [])
    services = [(s[0], float(s[1]), int(s[2])) for s in svc_raw]
    parts    = [(p[0], str(p[1]), int(p[2]), float(p[3]), int(p[4]))
                for p in prt_raw]

    photos = None
    if args.photos and os.path.isdir(args.photos):
        photos = sorted([
            os.path.join(args.photos, f) for f in os.listdir(args.photos)
            if f.lower().endswith(('.png', '.jpg', '.jpeg'))
        ])

    company_info = data.get('company', {})

    ok = fill_from_data(args.template, args.output, services, parts,
                        photo_paths=photos, company_info=company_info)
    if ok:
        print(f'已保存: {args.output}')
        print(f'服务 {len(services)} 条, 配件 {len(parts)} 条, '
              f'照片 {len(photos or [])} 张')
    else:
        print('填写失败', file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()
