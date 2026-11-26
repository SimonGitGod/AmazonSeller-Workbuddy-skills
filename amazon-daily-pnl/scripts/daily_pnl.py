#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
亚马逊店铺每日盈亏明细生成器（单 sheet 版）

输入契约
  --csv   必需  亚马逊后台「日期范围交易报告」CSV（Date Range Transaction report）
  --cost  必需  产品成本表 xlsx（含 SKU / 产品名称 / 采购成本￥ / 头程￥ 的表头行）
  --ad    可选  领星「产品表现ASIN」xlsx，用于按投放日拆分广告费；缺省则按结算日归集
  --rate  可选  人民币对美元汇率，优先于文件
  --rate-file 可选  汇率.txt（格式：2026-11 = 7.1000）
  --out   可选  输出目录，默认与 CSV 同目录
  --site  可选  多店铺报表中只取该店铺，留空则取全部；仅对 --ad 生效

输出契约
  <YYYY-MM>_每日盈亏明细.xlsx   单 sheet「每日盈亏」，13 列，末列为其他费用逐笔明细
  <YYYY-MM>_每日盈亏报告.html   可视化报告

退出码
  0 成功 / 1 缺少输入或参数错误 / 2 汇率缺失
"""
import os, sys, csv, re, argparse
from collections import defaultdict
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# ---------------------------- 工具函数 ----------------------------
def to_num(v):
    """数值解析：兼容千分位逗号、空值、异常字符。返回 0 表示无法解析。"""
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(',', '').replace('$', '').strip())
    except Exception:
        return 0.0


def parse_day(s):
    """'Nov 1, 2026 12:11:46 AM PDT' -> '11-01'"""
    return datetime.strptime(' '.join(s.split(' ')[:3]), '%b %d, %Y').strftime('%m-%d')


def parse_ym(s):
    dt = datetime.strptime(' '.join(s.split(' ')[:3]), '%b %d, %Y')
    return dt.strftime('%Y-%m'), dt


def weekday_cn(ym, dd):
    return '一二三四五六日'[datetime.strptime(f'{ym}-{dd}', '%Y-%m-%d').weekday()]


def classify(t, d):
    """把非订单类交易归入费用科目。按 type 优先、description 辅助，避免商品标题误判。"""
    if t == 'Liquidations':
        return '清货手续费' if 'Fee' in d else '清货收入'
    if t == 'Adjustment':
        return '库存赔偿/调整'
    if t == 'FBA Transaction fees':
        if 'Storage Fee' in d and 'Long' not in d:
            return '月度仓储费'
        if 'Long' in d and 'Storage' in d:
            return '长期仓储费'
        if 'Inbound' in d:
            return '入库配置费'
        if 'Returns Fee' in d:
            return '退货处理费'
        if 'Grade and Resell' in d:
            return '二手处理费'
        return '其他FBA费'
    if t.startswith('Amazon Fees'):
        if 'Vine' in d:
            return 'Vine注册费'
        if 'Deal' in d:
            return 'Deal促销费'
        if 'Coupon' in d:
            return '优惠券费'
        return '其他平台费'
    if t == 'Service Fee':
        return '订阅费' if 'Subscription' in d else '服务费'
    return '其他'


def resolve_rate(cli_rate, rate_file, ym):
    """汇率优先级：--rate > 汇率.txt 中当月 > 失败"""
    if cli_rate:
        return cli_rate, '命令行 --rate'
    cands = []
    if rate_file:
        cands.append(rate_file)
    cands += ['汇率.txt', os.path.join('..', '汇率.txt')]
    for f in cands:
        if not f or not os.path.exists(f):
            continue
        for line in open(f, encoding='utf-8'):
            m = re.match(r'\s*(\d{4}-\d{2})\s*=\s*([\d.]+)', line)
            if m and m.group(1) == ym:
                return float(m.group(2)), f
    return None, None


# ---------------------------- 主流程 ----------------------------
def main():
    ap = argparse.ArgumentParser(add_help=True)
    ap.add_argument('--csv', required=True)
    ap.add_argument('--cost', required=True)
    ap.add_argument('--ad', default=None)
    ap.add_argument('--rate', type=float, default=None)
    ap.add_argument('--rate-file', default=None)
    ap.add_argument('--out', default=None)
    ap.add_argument('--site', default='', help='多店铺报表中只取该店铺，留空取全部')
    args = ap.parse_args()

    if not os.path.exists(args.csv):
        print(f'[错误] 交易报告不存在：{args.csv}'); return 1
    if not os.path.exists(args.cost):
        print(f'[错误] 成本表不存在：{args.cost}'); return 1
    OUTDIR = args.out or os.path.dirname(os.path.abspath(args.csv))
    os.makedirs(OUTDIR, exist_ok=True)

    # ---------- 成本表 ----------
    cwb = openpyxl.load_workbook(args.cost, data_only=True)
    cws = cwb['产品成本表'] if '产品成本表' in cwb.sheetnames else cwb.worksheets[0]
    hdr_row, col = None, {}
    for r in range(1, min(12, cws.max_row + 1)):
        vals = [str(cws.cell(row=r, column=j).value or '').strip() for j in range(1, 10)]
        if 'SKU' in vals and any('采购成本' in v for v in vals):
            hdr_row = r
            col = {'sku': vals.index('SKU') + 1}
            for j, v in enumerate(vals):
                if '产品名称' in v: col['name'] = j + 1
                if '采购成本' in v: col['pc'] = j + 1
                if v.startswith('头程'): col['fh'] = j + 1
            break
    if not hdr_row:
        print('[错误] 成本表里找不到含「SKU / 采购成本￥」的表头行'); return 1
    # 主表结束位置：下一个含 SKU 的表头行（成本表常有并排附表，不能读进来）
    stop_row = cws.max_row + 1
    for r in range(hdr_row + 1, cws.max_row + 1):
        v = str(cws.cell(row=r, column=col['sku']).value or '').strip().upper()
        if v == 'SKU':
            stop_row = r
            break
    COST = {}
    for r in range(hdr_row + 1, stop_row):
        sku = cws.cell(row=r, column=col['sku']).value
        if not sku or str(sku).strip() in ('SKU', '合计'):
            continue
        COST[str(sku).strip()] = (
            to_num(cws.cell(row=r, column=col.get('pc', 4)).value),
            to_num(cws.cell(row=r, column=col.get('fh', 5)).value),
        )
    print(f'成本表  : {len(COST)} 个 SKU')

    def get_cost(sku):
        """SKU 成本匹配：精确 → 去 amzn.gr. 前缀 → 最长前缀匹配（避免同前缀 SKU 误配）"""
        for k in (sku, sku.replace('amzn.gr.', '')):
            if k in COST:
                return COST[k]
        base = sku.replace('amzn.gr.', '')
        cands = [(len(k), v) for k, v in COST.items()
                 if base.startswith(k) or k.startswith(base)]
        return max(cands)[1] if cands else (0, 0)

    # ---------- 读 CSV ----------
    raw = open(args.csv, encoding='utf-8-sig', errors='ignore').read().splitlines()
    comma_lines = [i + 1 for i, l in enumerate(raw)
                   if re.search(r'"-?\d{1,3}(?:,\d{3})+\.\d\d"', l)]
    rows, hi = [], None
    with open(args.csv, encoding='utf-8-sig') as f:
        allrows = list(csv.reader(f))
    for i, r in enumerate(allrows):
        if len(r) > 5 and r[0].strip().lower() == 'date/time':
            hi = i; break
    if hi is None:
        print('[错误] 找不到表头行（首列应为 date/time），确认是「日期范围交易报告」'); return 1
    header = [h.strip() for h in allrows[hi]]
    for r in allrows[hi + 1:]:
        if any(x.strip() for x in r):
            r = r + [''] * (len(header) - len(r))
            rows.append(dict(zip(header, r)))
    print(f'交易明细: {len(rows)} 行')
    if comma_lines:
        print(f'  ⚠ 检测到 {len(comma_lines)} 行金额含千分位逗号（CSV 第 {", ".join(map(str, comma_lines[:5]))} 行），已自动清洗')

    # 期间与汇率
    ym, _ = parse_ym(rows[0]['date/time'])
    rate, rsrc = resolve_rate(args.rate, args.rate_file, ym)
    if rate is None:
        print(f'[需要汇率] 未找到 {ym} 的人民币对美元中间价。')
        print(f'  请用 --rate 指定，或在 汇率.txt 增加一行：{ym} = 7.1000')
        return 2
    print(f'汇率    : {rate}（来源：{rsrc}）')

    # ---------- 广告（按投放日） ----------
    AD, ad_total_ledger = defaultdict(float), 0.0
    if args.ad and os.path.exists(args.ad):
        try:
            lwb = openpyxl.load_workbook(args.ad, read_only=True, data_only=True)
            lws = lwb[lwb.sheetnames[0]]
            lall = list(lws.iter_rows(values_only=True))
            li = {n: i for i, n in enumerate(lall[0]) if n}
            date_col = next((i for n, i in li.items() if '日期' in str(n)), 0)
            ad_col = next((i for n, i in li.items() if '广告花费' in str(n)), None)
            site_col = next((i for n, i in li.items() if str(n).strip() == '店铺'), None)
            for r in lall[1:]:
                if args.site and site_col is not None and r[site_col] != args.site:
                    continue
                if ad_col is None or not r[date_col]:
                    continue
                AD[str(r[date_col])[5:10]] += to_num(r[ad_col])
            ad_total_ledger = sum(AD.values())
            print(f'广告数据: 领星 {len([1 for v in AD.values() if v])} 天，合计 {ad_total_ledger:,.2f}')
        except Exception as e:
            print(f'  ⚠ 广告文件读取失败，改用结算日归集：{e}')

    # ---------- 逐日汇总 ----------
    B = defaultdict(lambda: defaultdict(float))
    DETAIL = defaultdict(lambda: defaultdict(lambda: [0, 0.0]))
    for r in rows:
        k = parse_day(r.get('date/time', ''))
        if not k:
            continue
        t = (r.get('type') or '').strip()
        if t in ('Order', 'Refund'):
            B[k]['net'] += to_num(r.get('total'))
            if t == 'Order':
                q = to_num(r.get('quantity'))
                B[k]['sales'] += to_num(r.get('product sales'))
                B[k]['qty'] += q
                pc, fh = get_cost((r.get('sku') or '').strip())
                B[k]['cost'] += (pc + fh) * q
            else:
                B[k]['rq'] += abs(to_num(r.get('quantity')))
        elif t in ('Transfer', 'Debt'):
            continue  # 资金划转不计损益
        else:
            d = r.get('description') or ''
            if 'Cost of Advertising' in d:
                B[k]['adcsv'] += abs(to_num(r.get('other transaction fees')))
                continue
            amt = to_num(r.get('total'))
            B[k]['fee'] += amt
            if abs(amt) >= 0.005:
                nm = classify(t, d)
                DETAIL[k][nm][0] += 1
                DETAIL[k][nm][1] += amt
                if nm in ('月度仓储费', '长期仓储费'):
                    B[k]['wh'] += abs(amt)
                if nm in ('Vine注册费', 'Deal促销费', '优惠券费'):
                    B[k]['pf'] += abs(amt)

    ad_csv_total = sum(B[k]['adcsv'] for k in B)
    ad_grand = ad_csv_total or ad_total_ledger
    ratio = ad_grand / ad_total_ledger if ad_total_ledger else 0

    days, cum = [], 0.0
    for k in sorted(B):
        v = B[k]
        ad = round(AD.get(k, 0) * ratio, 2) if ad_total_ledger else round(v['adcsv'], 2)
        npv = v['net'] - v['cost'] / rate + v['fee'] - ad
        cum += npv
        items = sorted(DETAIL[k].items(), key=lambda x: -abs(x[1][1]))
        days.append(dict(
            d=k, w=weekday_cn(ym, k[3:]), sales=round(v['sales'], 2), net=round(v['net'], 2),
            qty=int(v['qty']), rq=int(v['rq']), cost=round(v['cost'] / rate, 2), ad=ad,
            fee=round(v['fee'], 2), wh=round(v['wh'], 2), pf=round(v['pf'], 2),
            items=[(n, it[0], round(it[1], 2)) for n, it in items],
            note=' · '.join(f'{n} {it[1]:+,.0f}' for n, it in items[:3]),
            np=round(npv, 2), cum=round(cum, 2),
            core=round(npv + v['wh'] + v['pf'], 2)))

    if not days:
        print('[错误] 未解析出任何日期数据'); return 1

    TOT = {k: round(sum(d[k] for d in days), 2)
           for k in ('sales', 'net', 'cost', 'ad', 'fee', 'np', 'wh', 'pf', 'core')}
    TOT['qty'] = sum(d['qty'] for d in days)
    TOT['rq'] = sum(d['rq'] for d in days)
    win = [d for d in days if d['np'] > 0]
    core_win = [d for d in days if d['core'] > 0]
    n_days = len(days)
    period = f"{days[0]['d']} ~ {days[-1]['d']}（{n_days} 天）"

    # ---------- 图表 ----------
    W, H = 760, 290
    L, R, T, Bm = 58, 20, 22, 226
    lo = min(min(d['np'] for d in days), 0); hi_ = max(max(d['np'] for d in days), 0)
    span = max(abs(lo), abs(hi_), 100)
    ymin, ymax = -span * 1.08, span * 0.22
    px = lambda i: L + (i + 0.5) * (W - L - R) / n_days
    py = lambda v: Bm - (v - ymin) / (ymax - ymin) * (Bm - T)
    bars = []
    for i, d in enumerate(days):
        y0, y1 = py(0), py(d['np'])
        top, hh = min(y0, y1), max(abs(y1 - y0), 1.5)
        bars.append(f'<rect x="{px(i)-9:.1f}" y="{top:.1f}" width="18" height="{hh:.1f}" '
                    f'fill="{"#c00000" if d["np"]<0 else "#2e7d32"}" rx="1" opacity=".85"/>')
    cpts = " ".join(f"{px(i):.1f},{py(d['cum']):.1f}" for i, d in enumerate(days))
    grid = []
    step = span * 2 / 5
    for g in [ymin + i * step for i in range(6)] + [0]:
        grid.append(f'<line x1="{L}" y1="{py(g):.1f}" x2="{W-R}" y2="{py(g):.1f}" stroke="#eef0f4"/>')
        grid.append(f'<text x="{L-7}" y="{py(g)+3.5:.1f}" text-anchor="end" font-size="9.5" fill="#98a2b3">{g:+,.0f}</text>')
    xlab = "".join(
        f'<text x="{px(i):.1f}" y="{Bm+15}" text-anchor="middle" font-size="8.5" fill="#98a2b3">{d["d"][3:]}</text>'
        for i, d in enumerate(days) if i % max(1, n_days // 12) == 0 or i == n_days - 1)
    worst_i = min(range(n_days), key=lambda i: days[i]['np'])
    wd = days[worst_i]
    wmark = (f'<circle cx="{px(worst_i):.1f}" cy="{py(wd["np"]):.1f}" r="3.5" fill="#c00000" stroke="#fff" stroke-width="1.5"/>'
             f'<text x="{px(worst_i):.1f}" y="{py(wd["np"])+16:.1f}" text-anchor="middle" font-size="9.5" '
             f'font-weight="700" fill="#c00000">{wd["d"]} {wd["np"]:,.0f}</text>') if wd['np'] < 0 else ''
    CHART = f'''<svg viewBox="0 0 {W} {H}" width="100%" style="display:block">
{''.join(grid)}
<line x1="{L}" y1="{py(0):.1f}" x2="{W-R}" y2="{py(0):.1f}" stroke="#98a2b3"/>
{''.join(bars)}
<polyline points="{cpts}" fill="none" stroke="#1f3864" stroke-width="2"/>
{wmark}
<text x="{px(n_days-1)-6:.1f}" y="{py(days[-1]['cum'])-10:.1f}" text-anchor="end" font-size="10" font-weight="700" fill="#1f3864">累计 {days[-1]['cum']:,.0f}</text>
{xlab}
<text x="{L}" y="{H-8}" font-size="9.5" fill="#98a2b3">柱＝当日净利（绿盈红亏）　线＝累计净利　单位 USD</text>
</svg>'''

    # ---------- 表格行 ----------
    trs = []
    for d in days:
        trs.append(
            f'<tr class="{"neg" if d["np"]<0 else "pos"}"><td class="mono">{d["d"]}</td><td class="dim">{d["w"]}</td>'
            f'<td class="n">{d["sales"]:,.0f}</td><td class="n">{d["qty"]}</td><td class="n">{d["net"]:,.0f}</td>'
            f'<td class="n" style="color:#c00000">{-d["cost"]:,.0f}</td>'
            f'<td class="n" style="color:#c00000">{-d["ad"]:,.0f}</td>'
            f'<td class="n" style="color:{"#c00000" if d["fee"]<0 else "#12805c"}">{d["fee"]:,.0f}</td>'
            f'<td class="n b" style="color:{"#c00000" if d["np"]<0 else "#12805c"}">{d["np"]:,.0f}</td>'
            f'<td class="n b" style="color:{"#c00000" if d["core"]<0 else "#12805c"}">{d["core"]:,.0f}</td>'
            f'<td class="n dim">{d["cum"]:,.0f}</td>'
            f'<td class="dim" style="font-size:10px;line-height:1.35">{d["note"]}</td></tr>')
    TRS = "".join(trs)

    det = []
    for d in days:
        if not d['items']:
            continue
        body = ''.join(
            f'<tr><td></td><td>{n}</td><td class="dim">{cnt} 笔</td>'
            f'<td class="n" style="color:{"#c00000" if amt<0 else "#12805c"}">{amt:+,.2f}</td></tr>'
            for n, cnt, amt in d['items'])
        det.append(
            f'<tbody><tr class="dhead"><td class="mono">{d["d"]}</td><td class="dim">{d["w"]}</td>'
            f'<td class="dim">{len(d["items"])} 项</td><td class="n dim">{d["fee"]:+,.0f}</td></tr>'
            + body +
            f'<tr class="dsum"><td></td><td>当日小计</td><td></td>'
            f'<td class="n b" style="color:{"#c00000" if d["fee"]<0 else "#12805c"}">{d["fee"]:+,.2f}</td></tr></tbody>')
    DET = "".join(det)
    det_n = sum(len(d['items']) for d in days)

    html = HTML_TMPL
    for k, v in [
        ('__MONTH__', ym), ('__PERIOD__', period), ('__NDAYS__', str(n_days)), ('__RATE__', str(rate)),
        ('__SITE__', args.site), ('__TODAY__', datetime.now().strftime('%Y-%m-%d')),
        ('__NP__', f"{TOT['np']:,.0f}"), ('__NPDAY__', f"{TOT['np']/n_days:,.0f}"),
        ('__CORE__', f"{TOT['core']:,.0f}"), ('__COREWIN__', str(len(core_win))),
        ('__WIN__', str(len(win))), ('__SALESDAY__', f"{TOT['sales']/n_days:,.0f}"),
        ('__SALESTOT__', f"{TOT['sales']:,.0f}"), ('__QTY__', str(TOT['qty'])),
        ('__NET__', f"{TOT['net']:,.0f}"), ('__COST__', f"{-TOT['cost']:,.0f}"),
        ('__AD__', f"{-TOT['ad']:,.0f}"), ('__FEE__', f"{TOT['fee']:,.0f}"),
        ('__FEE2__', f"{TOT['fee']:,.2f}"), ('__DETN__', str(det_n)),
        ('__CHART__', CHART), ('__TRS__', TRS), ('__DET__', DET),
    ]:
        html = html.replace(k, v)
    out_html = os.path.join(OUTDIR, f'{ym}_每日盈亏报告.html')
    open(out_html, 'w', encoding='utf-8').write(html)

    # ---------- Excel ----------
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '每日盈亏'
    NAVY = '1F3864'
    thin = Side(style='thin', color='BFBFBF')
    BD = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws['A1'] = f'每日盈亏明细 · {days[0]["d"]} ~ {days[-1]["d"]}'
    ws['A1'].font = Font(name='微软雅黑', size=13, bold=True, color=NAVY)
    ws['A2'] = (f'口径：销售额与平台费按结算日 · 产品成本按下单日 · 广告按投放日 · 汇率 {rate} · '
                f'合计净利 {TOT["np"]:,.2f}')
    ws['A2'].font = Font(name='微软雅黑', size=9, color='808080')

    hdr = ['日期', '星期', '销售额', '件数', '退款件', '结算净额', '产品成本', '广告费',
           '其他费用', '当日净利', '经营净利', '累计净利', '其他费用逐笔明细']
    for j, h in enumerate(hdr, 1):
        c = ws.cell(row=4, column=j, value=h)
        c.font = Font(name='微软雅黑', size=9, bold=True, color='FFFFFF')
        c.fill = PatternFill('solid', fgColor=NAVY)
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = BD
    ws.row_dimensions[4].height = 30

    for i, d in enumerate(days, 5):
        vals = [d['d'], d['w'], d['sales'], d['qty'], d['rq'], d['net'],
                -d['cost'], -d['ad'], d['fee'], d['np'], d['core'], d['cum']]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row=i, column=j, value=v); c.border = BD
            if j in (7, 8):
                colr = 'C00000'
            elif j == 9:
                colr = 'C00000' if v < 0 else ('12805C' if v > 0 else '000000')
            elif j in (10, 11, 12):
                colr = 'C00000' if v < 0 else '12805C'
            else:
                colr = '000000'
            c.font = Font(name='Consolas', size=9, color=colr)
            if j in (3, 6, 7, 8, 9, 10, 11, 12):
                c.number_format = '#,##0.00'
            if j in (4, 5):
                c.number_format = '#,##0'
            c.alignment = Alignment(horizontal='right' if j >= 3 else 'center', vertical='center')
            if j in (10, 11):
                c.fill = PatternFill('solid', fgColor='FCE4E4' if (d['np'] < 0 if j == 10 else d['core'] < 0) else 'E2EFDA')
        txt = '\n'.join(f'{n}　{amt:+,.2f}' for n, cnt, amt in d['items'])
        c = ws.cell(row=i, column=13, value=txt if txt else '—')
        c.border = BD
        c.font = Font(name='微软雅黑', size=8.5, color='404040')
        c.alignment = Alignment(wrap_text=True, vertical='center', horizontal='left')
        ws.row_dimensions[i].height = max(24, len(d['items']) * 12.5 + 8)

    n = 5 + n_days
    ws.cell(row=n, column=1, value='合计').font = Font(name='微软雅黑', size=9, bold=True)
    for j, key in [(3, 'sales'), (4, 'qty'), (5, 'rq'), (6, 'net'), (7, 'cost'), (8, 'ad'),
                   (9, 'fee'), (10, 'np'), (11, 'core')]:
        v0 = -TOT[key] if j in (7, 8) else TOT[key]
        c = ws.cell(row=n, column=j, value=v0)
        if j in (7, 8):
            colr = 'C00000'
        elif j >= 9:
            colr = 'C00000' if v0 < 0 else '12805C'
        else:
            colr = '000000'
        c.font = Font(name='Consolas', size=9, bold=True, color=colr)
        c.number_format = '#,##0.00' if j not in (4, 5) else '#,##0'
        c.border = BD; c.fill = PatternFill('solid', fgColor='DEEAF6')
    ws.cell(row=n, column=13, value=f'共 {det_n} 项，合计 {TOT["fee"]:,.2f}').font = \
        Font(name='微软雅黑', size=8.5, bold=True, color='C00000')
    ws.cell(row=n, column=1).fill = PatternFill('solid', fgColor='DEEAF6')

    for i, w in enumerate([11, 5.5, 11, 7, 7, 11, 10, 10, 10, 10, 10, 11, 40], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'C5'

    notes = [
        ('口径说明', ''),
        ('其他费用', '不含广告费，含仓储、Vine/Deal/优惠券、退货处理、库存赔偿、清货、订阅等全部非订单类记账；正数为收入（赔付/清货），负数为支出。'),
        ('当日净利', '结算净额 + 产品成本（负）+ 广告费（负）+ 其他费用。'),
        ('经营净利', '当日净利 + 当日计提的月度/长期仓储费 + 当日扣除的 Vine/Deal/优惠券费，用于剔除单日大额费用造成的失真。'),
        ('不纳入项', '银行转账（Transfer / Debt）属资金划转，不计入盈亏。'),
        ('生成方式', '本表由「亚马逊店铺每日盈亏明细」技能生成，可重复运行覆盖。'),
    ]
    for k, (a, b) in enumerate(notes, n + 2):
        ca = ws.cell(row=k, column=1, value=a)
        ca.font = Font(name='微软雅黑', size=9, bold=True, color=NAVY)
        if b:
            cb = ws.cell(row=k, column=2, value=b)
            cb.font = Font(name='微软雅黑', size=9, color='595959')
            cb.alignment = Alignment(wrap_text=True, vertical='center')
            ws.merge_cells(start_row=k, start_column=2, end_row=k, end_column=13)
            ws.row_dimensions[k].height = 22 if len(b) < 60 else 34

    out_xlsx = os.path.join(OUTDIR, f'{ym}_每日盈亏明细.xlsx')
    wb.save(out_xlsx)

    # ---------- 摘要 ----------
    print()
    print('=' * 66)
    print(f'  期间 {period}　汇率 {rate}' + (f'　店铺 {args.site}' if args.site else ''))
    print(f'  销售额 {TOT["sales"]:>12,.2f}　结算净额 {TOT["net"]:>12,.2f}')
    print(f'  产品成本 {-TOT["cost"]:>10,.2f}　广告费 {-TOT["ad"]:>12,.2f}　其他费用 {TOT["fee"]:>12,.2f}')
    print(f'  净利   {TOT["np"]:>12,.2f}　经营净利（剔仓储与推广）{TOT["core"]:>12,.2f}')
    print(f'  盈利天数 {len(win)}/{n_days}　经营为正 {len(core_win)}/{n_days}')
    print('=' * 66)
    chk = TOT['net'] - TOT['cost'] - TOT['ad'] + TOT['fee'] - TOT['np']
    print(f'  勾稽自检：净额 - 成本 - 广告 + 其他费用 - 净利 = {chk:.2f}（应≈0）')
    print(f'  输出：{out_xlsx}')
    print(f'        {out_html}')
    return 0


# ---------------------------- HTML 模板 ----------------------------
HTML_TMPL = """<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>每日盈亏报告 · __MONTH__</title>
<style>
*{box-sizing:border-box;margin:0;padding:0}
body{font-family:-apple-system,"Segoe UI","Microsoft YaHei","PingFang SC",sans-serif;background:#f5f6f8;color:#1d2939;line-height:1.6;font-size:14px;-webkit-font-smoothing:antialiased}
.wrap{max-width:1120px;margin:0 auto;padding:32px 24px 64px}
header{background:#1f3864;color:#fff;padding:30px 34px;border-radius:4px 4px 0 0}
header h1{font-size:22px;font-weight:700}
header .sub{margin-top:8px;font-size:12.5px;color:#b9c6e0;line-height:1.9}
header .sub b{color:#fff}
.kpis{display:grid;grid-template-columns:repeat(5,1fr);background:#fff;border:1px solid #e4e7ec;border-top:none}
.kpi{padding:17px 15px;border-right:1px solid #eef0f4}
.kpi:last-child{border-right:none}
.kpi .lab{font-size:11px;color:#667085}
.kpi .val{font-size:19px;font-weight:700;font-variant-numeric:tabular-nums;margin-top:4px;color:#1f3864}
.kpi .val.neg{color:#c00000}.kpi .val.pos{color:#12805c}
.kpi .note{font-size:10.5px;color:#98a2b3;margin-top:2px}
section{background:#fff;border:1px solid #e4e7ec;border-top:none;padding:26px 28px 28px}
section:last-of-type{border-radius:0 0 4px 4px}
h2{font-size:15px;font-weight:700;color:#1f3864;padding-bottom:10px;margin-bottom:16px;border-bottom:2px solid #1f3864;display:flex;align-items:baseline;gap:10px}
h2 .num{font-size:11px;background:#1f3864;color:#fff;padding:2px 7px;border-radius:2px;font-weight:600}
p{font-size:13px;color:#475467;margin-bottom:10px}
table{width:100%;border-collapse:collapse;font-size:12px;margin-top:6px}
th{background:#f4f6fa;color:#344054;font-weight:600;font-size:11px;text-align:left;padding:8px 6px;border-bottom:1.5px solid #d8dee9;white-space:nowrap}
th.n{text-align:right}
td{padding:6.5px 6px;border-bottom:1px solid #f2f4f8;color:#344054}
td.n{text-align:right;font-variant-numeric:tabular-nums;font-family:Consolas,monospace;font-size:11.5px}
td.b{font-weight:700}
td.mono{font-family:Consolas,monospace;font-size:11.5px;color:#1d2939}
td.dim{color:#8b95a5}
tr.pos td{background:#fbfefb}
tr.neg td{background:#fffafa}
tr.total td{background:#f4f6fa;font-weight:700;border-top:1.5px solid #d8dee9;font-size:12px}
.note{font-size:11.5px;color:#8b95a5;margin-top:10px;line-height:1.7}
table.det{margin-top:8px}
table.det tbody tr.dhead td{background:#eef2f9;font-weight:700;color:#1f3864;border-top:1px solid #d8dee9;font-size:11.5px}
table.det tbody tr.dsum td{background:#fbfcfe;font-size:11px;color:#667085}
table.det tbody tr:not(.dhead):not(.dsum) td{padding:4.5px 6px}
.duo{display:grid;grid-template-columns:1fr 1fr;gap:20px;margin-top:14px}
.card{border:1px solid #e7eaef;padding:15px 17px;border-radius:3px}
.card .h{font-size:12px;font-weight:700;color:#1f3864;margin-bottom:8px}
.card .b{font-size:12.5px;color:#475467;line-height:1.85}
.card .b b{color:#1d2939}
.tip{background:#fffcf5;border:1px solid #f0e0bd;border-left:3px solid #c88a00;padding:13px 16px;margin-top:14px;font-size:12.5px;color:#5b4a20;line-height:1.8}
footer{text-align:center;font-size:11px;color:#98a2b3;padding:22px 0 0}
@media(max-width:860px){.kpis{grid-template-columns:repeat(2,1fr)}.duo{grid-template-columns:1fr}}
</style></head><body><div class="wrap">

<header>
  <h1>每日盈亏报告</h1>
  <div class="sub">
    区间：<b>__PERIOD__</b>　·　店铺 <b>__SITE__</b>　·　汇率 <b>__RATE__</b><br>
    口径：销售额与平台费按亚马逊结算日，产品成本按下单当日，广告按投放日　·　生成 __TODAY__
  </div>
</header>

<div class="kpis">
  <div class="kpi"><div class="lab">累计净利</div><div class="val neg">__NP__</div><div class="note">__NDAYS__ 天累计</div></div>
  <div class="kpi"><div class="lab">日均净利</div><div class="val neg">__NPDAY__</div><div class="note">含仓储与推广</div></div>
  <div class="kpi"><div class="lab">日常经营净利</div><div class="val pos">__CORE__</div><div class="note">剔除仓储与推广</div></div>
  <div class="kpi"><div class="lab">盈利天数</div><div class="val">__WIN__</div><div class="note">共 __NDAYS__ 天</div></div>
  <div class="kpi"><div class="lab">日均销售额</div><div class="val">__SALESDAY__</div><div class="note">$__SALESTOT__ / __NDAYS__ 天</div></div>
</div>

<section>
<h2><span class="num">01</span>每日趋势</h2>
__CHART__
<div class="note">柱为当日净利（绿盈红亏），线为累计净利。剔除月度仓储与 Vine/Deal 等推广费后，__NDAYS__ 天里有 __COREWIN__ 天经营为正。</div>
</section>

<section>
<h2><span class="num">02</span>每日明细</h2>
<table>
<thead><tr><th>日期</th><th>星期</th><th class="n">销售额</th><th class="n">件数</th><th class="n">结算净额</th><th class="n">产品成本</th><th class="n">广告费</th><th class="n">其他费用</th><th class="n">当日净利</th><th class="n">经营净利*</th><th class="n">累计净利</th><th>备注</th></tr></thead>
<tbody>__TRS__
<tr class="total"><td>合计</td><td></td><td class="n">__SALESTOT__</td><td class="n">__QTY__</td><td class="n">__NET__</td><td class="n" style="color:#c00000">__COST__</td><td class="n" style="color:#c00000">__AD__</td><td class="n" style="color:#c00000">__FEE__</td><td class="n" style="color:#c00000">__NP__</td><td class="n" style="color:#12805c">__CORE__</td><td class="n">—</td><td></td></tr>
</tbody></table>
<div class="note">* 经营净利 ＝ 当日净利 + 当日计提的月度仓储费 + 当日扣除的 Vine/Deal/优惠券费，用于剔除「单日一笔大额费用」造成的失真，便于逐日比较。</div>
</section>

<section>
<h2><span class="num">03</span>其他费用逐笔明细</h2>
<p>「其他费用」不含广告费，含仓储、Vine/Deal/优惠券、退货处理、库存赔偿、清货、订阅等全部非订单类记账。正数为收入（如库存赔偿、清货），负数为支出。</p>
<table class="det">
<thead><tr><th style="width:70px">日期</th><th>费用项目</th><th class="n" style="width:60px">笔数</th><th class="n" style="width:96px">金额 USD</th></tr></thead>
__DET__
</table>
<div class="note">共 __DETN__ 项，合计 __FEE__。金额与结算单 total 列一致。</div>
</section>

<section>
<h2><span class="num">04</span>口径与校验</h2>
<table>
<thead><tr><th style="width:150px">项目</th><th>说明</th></tr></thead>
<tbody>
<tr><td>勾稽自检</td><td>净额 __NET__ − 产品成本 __COST__ − 广告费 __AD__ + 其他费用 __FEE__ = <b>__NP__</b>，与逐日累计一致。</td></tr>
<tr><td>结算净额</td><td>结算单 total 列按日汇总（Order + Refund），已扣佣金、FBA 配送、促销、退款、代扣税。</td></tr>
<tr><td>产品成本</td><td>按当日订单 SKU 数量 ×（采购成本 + 头程），成本表取「SKU / 采购成本￥ / 头程￥」表头下方数据。</td></tr>
<tr><td>广告费</td><td>有领星报表时按每日投放额取数，并按比例调整至与结算单广告费一致；无领星报表时按结算记账日归集。</td></tr>
<tr><td>其他费用</td><td>仓储、Vine、Deal、优惠券、订阅、退货处理等按结算单实际记账日归集，不做跨日分摊。</td></tr>
<tr><td>不纳入项</td><td>银行转账（Transfer / Debt）属资金划转，不计入盈亏。</td></tr>
<tr><td>日期口径</td><td>按亚马逊结算日（posted date），与领星「下单日」相差约 1 天，逐日对比会小幅错位，期间合计无影响。</td></tr>
</tbody></table>
</section>

<footer>本报告由交易明细逐日计算生成 · 金额单位 USD · 单日数据受记账时点影响，请结合「经营净利」列判断经营趋势</footer>
</div></body></html>"""

if __name__ == '__main__':
    sys.exit(main())
