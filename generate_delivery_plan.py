#!/usr/bin/env python3
"""
Chessnut 库存预测 & 工厂交付计划生成器
数据源: Shopify销售CSV + 亚马逊订单Excel + 仓库库存Excel + 缺货未发Excel
输出: output/工厂交付计划.xlsx
"""
import csv, os, re, math
from collections import defaultdict
from datetime import datetime
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Border, Side, PatternFill, Alignment
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.abspath(__file__))

# SKU合并: CA100, CA-100, CA100-A 是同一个产品
SKU_MERGE = {"CA100": "CA100", "CA-100": "CA100", "CA100-A": "CA100"}
def merge_sku(sku):
    return SKU_MERGE.get(sku, sku)

def load_country_map():
    wb = load_workbook(os.path.join(BASE, 'data/国家-发货仓库映射.xlsx'), data_only=True)
    m = {}
    for r in range(2, wb['Sheet1'].max_row+1):
        c = wb['Sheet1'].cell(r, 1).value
        w = wb['Sheet1'].cell(r, 2).value
        if c and w: m[c.strip()] = w.strip()
    return m

def load_backlog():
    wb = load_workbook(os.path.join(BASE, 'data/缺货未发数据.xlsx'), data_only=True)
    bl = {}
    for r in range(2, wb['Sheet1'].max_row+1):
        sku = wb['Sheet1'].cell(r, 1).value
        if not sku: continue
        sku = str(sku).strip()
        bl[sku] = {'EU': int(wb['Sheet1'].cell(r, 2).value or 0),
                   'US': int(wb['Sheet1'].cell(r, 3).value or 0),
                   'HK': int(wb['Sheet1'].cell(r, 4).value or 0)}
    return bl

def load_inventory():
    wb = load_workbook(os.path.join(BASE, 'data/仓库库存明细.xlsx'), data_only=True)
    wh = {}
    cur = None
    for r in range(1, wb['Sheet1'].max_row+1):
        v = wb['Sheet1'].cell(r, 1).value
        if v and isinstance(v, str): cur = v.strip(); wh[cur] = {}
        sku = wb['Sheet1'].cell(r, 2).value
        if sku and cur and isinstance(sku, str) and sku != 'SKU':
            sku = sku.strip()
            sv = wb['Sheet1'].cell(r, 3).value
            if sv is None or (isinstance(sv, str) and not sv.isdigit()): sv = 0
            t = wb['Sheet1'].cell(r, 4).value
            tq = sum(int(n) for n in re.findall(r'\d+', str(t))) if t else 0
            wh[cur][merge_sku(sku)] = {'stock': int(sv), 'transit': tq}
    return wh

def load_shopify(cw_func):
    sw = defaultdict(lambda: defaultdict(lambda: defaultdict(int)))
    sales_dir = os.path.join(BASE, 'data/shopify_sales')
    for f in sorted(os.listdir(sales_dir)):
        if not f.endswith('.csv') or f == '近7天.csv': continue
        with open(os.path.join(sales_dir, f), 'r') as fh:
            for row in csv.DictReader(fh):
                fn = f.replace('.csv', '')
                try:
                    mk = datetime.strptime(fn, '%Y.%m').strftime('%Y-%m')
                    sku = row['Product variant SKU'].strip()
                    o = int(row.get('Orders', 0) or 0)
                    c = row['Shipping country'].strip()
                except: continue
                sw[mk][cw_func(c)][merge_sku(sku)] += o
    return sw

def load_amazon():
    wb = load_workbook(os.path.join(BASE, 'data/亚马逊订单数据.xlsx'), data_only=True)
    amz_ms = ['2024-09','2024-10','2024-11','2024-12','2025-01','2025-02','2025-03',
              '2025-04','2025-05','2025-06','2025-07','2025-08','2025-09','2025-10',
              '2025-11','2025-12','2026-01','2026-02','2026-03']
    amz_sm = {'德国仓':'amz_de','美国仓':'amz_us','英国':'amz_uk'}
    ad = defaultdict(lambda: defaultdict(lambda: defaultdict(int)))
    cs = None
    for r in range(3, wb['Sheet1'].max_row+1):
        site = wb['Sheet1'].cell(r, 9).value
        sku = wb['Sheet1'].cell(r, 10).value
        if site and site not in ('(空白)','总计'): cs = amz_sm.get(site)
        if sku and cs and sku != '总计':
            for i, m in enumerate(amz_ms):
                v = wb['Sheet1'].cell(r, 11+i).value
                if v and isinstance(v, (int,float)): ad[m][cs][merge_sku(sku)] += int(v)
    return ad


# SKU合并: CA100, CA-100, CA100-A 是同一个产品
SKU_MERGE = {"CA100": "CA100", "CA-100": "CA100", "CA100-A": "CA100"}
def merge_sku(sku):
    return SKU_MERGE.get(sku, sku)

def main():
    country_wh = load_country_map()
    backlog = load_backlog()
    raw_wh = load_inventory()
    cw = lambda c: country_wh.get(c, 'HK')
    sw = load_shopify(cw)
    ad = load_amazon()

    WHS = [
        ('香港仓(合并)', '1个月', 1.0, 'HK', 'HK', ['HK仓库', '嘀嗒嘀前置仓\n（在工厂）']),
        ('谷仓捷克仓',   '70天',  2.33, 'EU', 'EU', ['谷仓捷克仓']),
        ('谷仓美西仓',   '45天',  1.5,  'US', 'US', ['谷仓美西仓']),
        ('亚马逊美国',   '45天',  1.5,  'amz_us', None, ['亚马逊美国']),
        ('亚马逊德国仓', '70天',  2.33, 'amz_de', None, ['亚马逊德国仓']),
        ('亚马逊英国仓', '1个月', 1.0,  'amz_uk', None, ['亚马逊英国仓']),
    ]

    all_ms = sorted(set(list(sw.keys()) + list(ad.keys())))
    wm = defaultdict(lambda: defaultdict(lambda: defaultdict(int)))
    for m in all_ms:
        for t in WHS:
            name, _, _, sk, _, _ = t
            if sk in ('HK','EU','US'):
                for sku, qty in sw[m][sk].items(): wm[m][name][sku] += qty
            elif sk in ('amz_de','amz_us','amz_uk'):
                for sku, qty in ad[m][sk].items(): wm[m][name][sku] += qty

    # Seasonality
    wmo = defaultdict(lambda: defaultdict(list))
    for m in all_ms:
        if m[:4] in ('2024','2025'):
            mo = int(m[5:7])
            for t in WHS:
                name = t[0]
                tt = sum(wm[m][name].values())
                if tt > 0: wmo[name][mo].append(tt)

    wss = {}
    for t in WHS:
        name = t[0]
        tot = sum(sum(v) for v in wmo[name].values())
        cnt = sum(len(v) for v in wmo[name].values())
        avg = tot/cnt if cnt else 1
        wss[name] = {}
        for mo in range(1,13):
            vals = wmo[name][mo]
            ma = sum(vals)/len(vals) if vals else 0
            wss[name][mo] = ma/avg if avg else 1
        if wss[name].get(3,0) == 0: wss[name][3] = 0.01

    # Recent 6 months
    rms = all_ms[-6:]
    wr = defaultdict(lambda: defaultdict(lambda: {'o':0,'c':0}))
    for m in rms:
        for t in WHS:
            name = t[0]
            for sku, qty in wm[m][name].items():
                wr[sku][name]['o'] += qty; wr[sku][name]['c'] += 1

    def base(sku, name):
        if wr[sku][name]['c'] == 0: return 0
        vals = [wm[m][name].get(sku,0) for m in rms]
        if not vals or max(vals)==0: return 0
        if sku in ('CM100-W','CM100-P'):
            r2 = vals[-2:]; return sum(r2)/len(r2)
        ws_ = [1,1.2,1.4,1.6,1.8,2.0]
        return sum(v*w for v,w in zip(vals,ws_[:len(vals)]))/sum(ws_[:len(vals)])

    # Compute
    all_skus = set()
    for t in WHS:
        name, _, _, _, _, stks = t
        for m in all_ms: all_skus.update(wm[m][name].keys())
        for stk in stks:
            if stk in raw_wh: all_skus.update(raw_wh[stk].keys())

    res = {}
    for sku in sorted(all_skus):
        res[sku] = {}
        for t in WHS:
            name, lt_l, lt, sk, bk, stks = t
            stock = transit = 0
            for stk in stks:
                sd = raw_wh.get(stk, {}).get(sku, {'stock':0,'transit':0})
                stock += sd['stock']; transit += sd['transit']
            bl = backlog.get(sku,{}).get(bk,0) if bk else 0
            op = stock + transit; av = max(0, op - bl)
            b = base(sku, name)
            if b < 0.5 and op == 0 and bl == 0: continue
            gr = 0.80 if sku in ('CM100-W','CM100-P') else 0.50
            mg = (1+gr)**(1/12)-1
            seas = wss[name]
            df = {}
            for i in range(12):
                mo = 4+i; moy = (mo-1)%12+1
                df[mo] = round(b*(1+mg)**(i+1)*seas[moy]/seas[3])
            inv = av; ords = {}; dems = {}
            bl_r = bl; bl_mc = min(3,6) if bl > 0 else 0
            for i in range(6):
                mo = 4+i; dm = df[mo]; dems[mo] = dm; inv -= dm
                if bl_r > 0 and i < bl_mc:
                    bt = bl_r if i == bl_mc-1 else min(round(bl/bl_mc),bl_r)
                    bl_r -= bt; inv -= bt
                arr = mo + math.ceil(lt) if lt > 0 else mo
                ad2 = df.get(arr, dm)
                oq = round(-inv+ad2) if inv < 0 else round(ad2)
                oq = min(oq, round(ad2*1.8))
                ords[mo] = oq; inv += oq
            if any(v>0 for v in ords.values()) or op > 0 or bl > 0:
                res[sku][name] = {'name':name,'st':stock,'tr':transit,'bl':bl,'op':op,'av':av,
                                  'ma':round(b),'lt':lt_l,'ords':ords,'dems':dems}

    active = [s for s in sorted(res) if res[s]]
    active.sort(key=lambda s: sum(sum(d['ords'].values()) for d in res[s].values()), reverse=True)

    # Output XLSX
    wb = Workbook(); ws1 = wb.active; ws1.title = "工厂交付计划"
    tb = Border(left=Side('thin'),right=Side('thin'),top=Side('thin'),bottom=Side('thin'))
    hf = Font(bold=True, size=10)
    hfill = PatternFill('solid', fgColor='D9E1F2')
    yfill = PatternFill('solid', fgColor='FFEB9C')
    gfill = PatternFill('solid', fgColor='C6EFCE')
    sku_f = PatternFill('solid', fgColor='F2F2F2')
    org_f = PatternFill('solid', fgColor='F4B084')
    red_f = PatternFill('solid', fgColor='FFC7CE')
    blu_f = PatternFill('solid', fgColor='BDD7EE')
    ctr = Alignment(horizontal='center', vertical='center')

    r = 1
    hdrs = ['SKU','仓库','期初库存','缺货未发','可用库存','月均销量','交期']
    for mo in ['4月','5月','6月','7月','8月','9月']: hdrs += [f'{mo}预估销量',f'{mo}需交付']
    hdrs.append('半年交付合计')
    for c, h in enumerate(hdrs, 1):
        cl = ws1.cell(r,c,h); cl.font=hf; cl.border=tb; cl.alignment=ctr
        if c<=7: cl.fill=hfill
        elif c%2==0: cl.fill=blu_f
        else: cl.fill=yfill

    r = 2
    for sku in active:
        wl = list(res[sku].items())
        if not wl: continue
        sr = r; hot = sku in ('CM100-W','CM100-P'); fl = org_f if hot else sku_f
        for idx, (wk, d) in enumerate(wl):
            if idx == 0:
                ws1.cell(r,1,f"{sku} (80%增长)" if hot else sku).font = Font(bold=True)
                ws1.cell(r,1).fill = fl
            ws1.cell(r,1).border=tb; ws1.cell(r,2,d['name']).border=tb
            ws1.cell(r,3,d['op']).border=tb
            bc = ws1.cell(r,4,d['bl'] if d['bl']>0 else ''); bc.border=tb
            if d['bl']>0: bc.fill=red_f; bc.font=Font(bold=True,color="9C0006")
            ws1.cell(r,5,d['av']).border=tb; ws1.cell(r,6,d['ma']).border=tb; ws1.cell(r,7,d['lt']).border=tb
            to = 0
            for i, mo in enumerate(range(4,10)):
                dm = d['dems'].get(mo,0); od = d['ords'].get(mo,0)
                cd=8+i*2; co=9+i*2
                ws1.cell(r,cd,dm).border=tb; ws1.cell(r,cd).alignment=ctr; ws1.cell(r,cd).number_format='#,##0'
                if dm>0: ws1.cell(r,cd).fill=blu_f
                ws1.cell(r,co,od).border=tb; ws1.cell(r,co).alignment=ctr; ws1.cell(r,co).number_format='#,##0'
                if od>0: ws1.cell(r,co).fill=yfill; ws1.cell(r,co).font=Font(bold=True)
                to += od
            ws1.cell(r,20,to).border=tb; ws1.cell(r,20).font=Font(bold=True); ws1.cell(r,20).alignment=ctr; ws1.cell(r,20).number_format='#,##0'
            r += 1
        if len(wl)>1:
            ws1.cell(r,1,"").border=tb; ws1.cell(r,2,"合计").font=Font(bold=True); ws1.cell(r,2).fill=gfill; ws1.cell(r,2).border=tb
            ws1.cell(r,3,sum(d2['op'] for _,d2 in wl)).border=tb; ws1.cell(r,3).font=Font(bold=True)
            tb2=sum(d2['bl'] for _,d2 in wl); bcc=ws1.cell(r,4,tb2 if tb2>0 else ''); bcc.border=tb; bcc.font=Font(bold=True)
            if tb2>0: bcc.fill=red_f
            ws1.cell(r,5,sum(d2['av'] for _,d2 in wl)).border=tb; ws1.cell(r,5).font=Font(bold=True)
            ws1.cell(r,6,sum(d2['ma'] for _,d2 in wl)).border=tb; ws1.cell(r,6).font=Font(bold=True)
            ws1.cell(r,7,"").border=tb
            gr2=0
            for i,mo in enumerate(range(4,10)):
                cd=8+i*2; co=9+i*2
                md=sum(d2['dems'].get(mo,0) for _,d2 in wl)
                ws1.cell(r,cd,md).border=tb; ws1.cell(r,cd).font=Font(bold=True); ws1.cell(r,cd).alignment=ctr; ws1.cell(r,cd).number_format='#,##0'; ws1.cell(r,cd).fill=blu_f
                mt=sum(d2['ords'].get(mo,0) for _,d2 in wl)
                ws1.cell(r,co,mt).border=tb; ws1.cell(r,co).font=Font(bold=True); ws1.cell(r,co).alignment=ctr; ws1.cell(r,co).number_format='#,##0'
                if mt>0: ws1.cell(r,co).fill=gfill
                gr2+=mt
            ws1.cell(r,20,gr2).border=tb; ws1.cell(r,20).font=Font(bold=True,size=11); ws1.cell(r,20).fill=gfill; ws1.cell(r,20).alignment=ctr; ws1.cell(r,20).number_format='#,##0'
            ws1.merge_cells(start_row=sr,start_column=1,end_row=sr+len(wl)-1,end_column=1)
            ws1.cell(sr,1).alignment=Alignment(vertical='center')
            r+=1
        r+=1

    ws1.column_dimensions['A'].width=20; ws1.column_dimensions['B'].width=16
    for c in 'CDEFG': ws1.column_dimensions[c].width=10
    for c in range(8,21): ws1.column_dimensions[get_column_letter(c)].width=12
    ws1.freeze_panes='A2'

    out = os.path.join(BASE, 'output/工厂交付计划.xlsx')
    wb.save(out)
    print(f'导出: {out}')

if __name__ == '__main__':
    main()
