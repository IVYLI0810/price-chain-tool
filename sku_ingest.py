"""
大促历史价格底表 · 入库脚本
──────────────────────────────────────────────
读取钉钉在线表格「大促历史价格底表汇总」导出的 xlsx（每期一个 sheet），
清洗归一 + 同款汇聚（主键=承接ID/商品ID + SKU选项，不用承接SKU ID），
输出纯文本底表 sku_detail.csv（GitHub 网页可直接上传）。

每期 sheet 的原始列（列名各期略有差异，脚本按别名自动识别）：
  对接人 / 渠道名 / 供给类型 / 商品ID / 商品名 / 承接SKU ID / SKU选项
  商品报名原价(달러)=报名价 / code补贴美金 / 叠加补贴力度 / 最终价格=到手价

用法：
    python3 sku_ingest.py "/path/大促历史价格底表汇总.xlsx"
    python3 sku_ingest.py            # 用默认路径

底表更新流程：钉钉表格导出 xlsx → 跑本脚本 → 把生成的 sku_detail.csv 上传到仓库。
"""

import collections
import re
import sys
from pathlib import Path

import openpyxl
import pandas as pd

import sku_group as SG

_HERE = Path(__file__).parent
CSV_OUT = _HERE / 'sku_detail.csv'
DEFAULT_XLSX = '/Users/iivyli/Downloads/大促历史价格底表汇总.xlsx'

# 韩币折算（整行统一口径，报名价与到手价必须同币种，否则两价配不上）：
#   任一价 >= 1000 → 判韩币候选；但若折算后到手价 < $1，说明这本来就是高价美金品
#   （如 cycplus T7 报名$1,699/到手$1,149，品名自写「6月最终价：$1,284」），退回美金并标注。
#   这样 ₩36,000 玩具水枪（$26.47）能折，$1,149 不会误折成 $0.84。
KRW_RATE = 1360.0
KRW_TRIGGER = 1000.0
KRW_FLOOR_USD = 1.0
# 各期折算实际用的汇率不一样，从源表「同承接ID+同SKU选项」的美金行↔韩币行反推出来的：
#   26-6月 102,648₩ ↔ $68.432 = 1:1500 | 26-8月 109,186₩ ↔ $72.7907 = 1:1500
#   26-11月 498,800₩ ↔ $358.849 = 1:1390（50 组配对全部命中）| 26-3月无韩币行
# 用统一 1360 会把 26-6/8月 抬高 ~9.3%、26-11月 抬高 ~2.2%。新期次默认回落 KRW_RATE。
KRW_RATE_BY_PERIOD = {'26-6月': 1500.0, '26-8月': 1500.0, '26-11月': 1390.0}
HAITUO_RE = re.compile(r'海托|海外托管|海托管')

# 同款汇聚：同 SKU 多行价差超过该比例 → 标存疑，仍取最低
GAP_ALERT = 0.01

# 输出期次顺序 = 底表 sheet 顺序（新→旧无所谓，这里按日历序）
PERIOD_ORDER = ['26-3月', '26-6月', '26-8月', '26-11月']

OUT_COLS = ['period', 'std_name', 'product_id', 'sku_id', 'sku_raw',
            'signup_price', 'price', 'subsidy_usd', 'supply_type',
            'channel', 'manager', 'src_currency', 'signup_src', 'final_src',
            'krw_rate', 'src_row', 'n_dup', 'flag', 'raw_val',
            # SKU 维度归一（sku_group）：跨期把「颜色=Black / Black / 검정색」并成同一簇
            'opt_canon', 'opt_extra', 'sku_group_id', 'spec_group_id']

# 韩币原值展示串：₩102,648 → $68.43（1:1500）
SRC_FMT = '{:,.0f}₩→${:g}{}'


def src_note(src_currency, src_val, usd_val, krw_rate):
    """美金行返回空串（原值就是美金，不必重复展示）；韩币行返回带汇率的换算串。"""
    if src_currency != 'KRW' or not src_val or usd_val is None:
        return ''
    try:
        rate = float(krw_rate) if str(krw_rate).strip() else KRW_RATE
    except (TypeError, ValueError):
        rate = KRW_RATE
    return SRC_FMT.format(float(src_val), float(usd_val), f'（1:{rate:g}）')

# 选项列里的脏值：占位说明、币种标注、误填的裸 SKU ID
DIRTY_OPTION_RE = re.compile(
    r'^\s*(?:[—\-–]\s*（?.{0,12}(?:未匹配|无sku|待补).{0,12}）?|韩币?价|krw\s*价?|\d{15,20})\s*$', re.I)


def _norm_hdr(v) -> str:
    """表头归一：去换行/空格、转小写，便于别名匹配。"""
    s = str(v or '')
    s = re.sub(r'\s+', '', s)
    return s.lower()


def classify_header(cell) -> str:
    """按别名规则把一个表头单元格归到逻辑字段；不认则返回 ''。
    规则顺序很重要：先判「选项/报名/最终」等长词，再判泛化的 sku / 商品id。"""
    h = _norm_hdr(cell)
    if not h:
        return ''
    if '옵션' in h or '选项' in h:
        return 'sku_raw'
    if '报名原价' in h or '노미네이션' in h:
        return 'signup_raw'
    if '最终价格' in h or '최종' in h:
        return 'final_raw'
    if 'code补贴' in h or '코드' in h:
        return 'subsidy_raw'
    if '叠加补贴' in h or '중복' in h:
        return 'discount_rate'
    if '供给类型' in h:
        return 'supply_type'
    if '对接人' in h or '매니저' in h:
        return 'manager'
    if '渠道名' in h or '频道名' in h or '채널명' in h:
        return 'channel'
    if '商品名' in h or '상품명' in h:
        return 'std_name'
    if 'sku' in h:
        return 'sku_id'
    if '商品id' in h or '承接id' in h or '상품id' in h:
        return 'product_id'
    return ''


def find_header_row(rows, max_scan=5):
    """表头行自动识别：26-8月 第1行是活动备注、表头在第2行。
    取前 max_scan 行里别名命中数最多的一行。"""
    best_i, best_n = None, 0
    for i, r in enumerate(rows[:max_scan]):
        n = sum(1 for c in r if classify_header(c))
        if n > best_n:
            best_i, best_n = i, n
    if best_i is None or best_n < 6:
        raise ValueError(f'识别不到表头行（别名仅命中 {best_n} 列）')
    return best_i


def to_num(v):
    """'1,02648' / '$32.60' / ' 68.43 ' → float；非数字返回 None。"""
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip()
    if not s or s.lower() in ('nan', 'none', 'null', '-', '—'):
        return None
    s = re.sub(r'[$,€₩\s]', '', s)
    m = re.match(r'^-?\d+(?:\.\d+)?', s)
    return float(m.group()) if m else None


def krw_rate_for(period):
    return KRW_RATE_BY_PERIOD.get(str(period or '').strip(), KRW_RATE)


def row_currency(signup, final, rate=None):
    """整行判币种 → (是否韩币, 备注)。报名价与到手价必须同币种，否则两价配不上。"""
    rate = rate or KRW_RATE
    vals = [v for v in (signup, final) if v is not None]
    if not vals or max(vals) < KRW_TRIGGER:
        return False, ''
    conv = [v / rate for v in vals]
    if min(conv) < KRW_FLOOR_USD:
        return False, f'大额未折(${max(vals):,.0f}，折算后不足${KRW_FLOOR_USD:g}，判为高价美金品)'
    return True, ''


def clean_option(v) -> str:
    s = str(v or '').strip()
    if not s or s.lower() in ('nan', 'none', 'null'):
        return ''
    if DIRTY_OPTION_RE.match(s):
        return ''
    return re.sub(r'\s*\r?\n\s*', ' | ', s).strip()


# 承接SKU ID = 17位、1200开头；商品ID(承接ID) = 16位、1005开头。
# 源表一个单元格里常用换行塞多个 SKU ID（一行覆盖几个规格同价），必须拆开——
# 直接 re.sub(r'\D') 会把它们拼成 34~136 位的巨串，跨商品ID检测也就失效了。
SKU_ID_RE = re.compile(r'1200\d{13}')
MISPLACED_PID_RE = re.compile(r'1005\d{11}')


def split_sku_ids(v):
    """承接SKU ID 单元格 → (合法SKU ID列表, 异常说明)。"""
    s = str(v or '').strip()
    if not s or s.lower() in ('nan', 'none', 'null'):
        return [], ''
    ids = SKU_ID_RE.findall(s)
    if ids:
        return list(dict.fromkeys(ids)), ''
    if MISPLACED_PID_RE.search(s):
        return [], '承接SKU ID列填的是商品ID(1005开头)'
    if re.search(r'\d{9,}', s):
        return [], f'承接SKU ID格式异常(纯数字{len(re.sub(r"[^0-9]", "", s))}位，非17位)'
    return [], f'承接SKU ID列是文本（{(s[:24])}）'


def read_sheet(ws, period, warn):
    """单个 sheet → 行级清洗后的记录列表。"""
    rows = list(ws.iter_rows(values_only=True))
    h = find_header_row(rows)
    mapping = {}
    for j, cell in enumerate(rows[h]):
        f = classify_header(cell)
        if f and f not in mapping:
            mapping[f] = j

    missing = [k for k in ('std_name', 'final_raw', 'signup_raw') if k not in mapping]
    if missing:
        raise ValueError(f'{period} 缺关键列 {missing}，表头={rows[h]}')

    def g(r, key):
        j = mapping.get(key)
        return r[j] if j is not None and j < len(r) else None

    recs, carry = [], {}
    rate = krw_rate_for(period)
    ident_cols = ('std_name', 'product_id', 'channel', 'manager', 'supply_type')
    for src_row, r in enumerate(rows[h + 1:], start=h + 2):
        if r is None or all(c in (None, '') for c in r):
            continue
        # 合并单元格续行：商品名/ID/渠道等留空 → 沿用上一行
        for k in ident_cols:
            v = str(g(r, k) or '').strip()
            if v and v.lower() in ('nan', 'none', 'null'):
                v = ''
            if v:
                carry[k] = v
            elif k in carry:
                v = carry[k]
            else:
                carry[k] = ''
        std_name = carry['std_name']
        if not std_name:
            continue
        supply = carry['supply_type']
        signup_raw = to_num(g(r, 'signup_raw'))
        final_raw = to_num(g(r, 'final_raw'))
        sub_raw = to_num(g(r, 'subsidy_raw'))
        is_krw, ccy_note = row_currency(signup_raw, final_raw, rate)
        div = rate if is_krw else 1.0
        # 只留到分：韩币折算会带出 4 位小数（202.9776 / 202.9785），页面本来就只显示到分，
        # 留着小数尾巴会被下游当成「同期同簇价格不一样」，白报一堆假异常。韩币原值在
        # signup_src / final_src 里，圆整美金不影响核对。
        signup_usd = round(signup_raw / div, 2) if signup_raw is not None else None
        final_usd = round(final_raw / div, 2) if final_raw is not None else None
        sub_usd = round(sub_raw / div, 2) if sub_raw is not None else None
        cur = 'KRW' if is_krw else 'USD'
        sku_ids, sku_note = split_sku_ids(g(r, 'sku_id'))
        # 源表存在负数/零到手价（补贴大于报名价的赠品），不能当成"最低价"被选中 → 置空并标注
        notes = [x for x in (ccy_note, sku_note) if x]
        if final_usd is not None and final_usd <= 0:
            notes.append(f'到手价非正数(源值{final_raw:g})')
            final_usd = None
        if signup_usd is not None and signup_usd <= 0:
            notes.append(f'报名价非正数(源值{signup_raw:g})')
            signup_usd = None
        if is_krw and final_raw:
            warn.append(f'{period}: 韩币价 {final_raw:,.0f} → ${final_usd:.2f}（1:{rate:g}）')
        recs.append({
            'period': period,
            'std_name': std_name,
            'product_id': str(carry['product_id']).strip(),
            'sku_id': ' / '.join(sku_ids) if len(sku_ids) > 1 else (
                sku_ids[0] if sku_ids else re.sub(r'\D', '', str(g(r, 'sku_id') or ''))),
            'sku_ids': sku_ids,
            'sku_raw': clean_option(g(r, 'sku_raw')),
            'signup_price': signup_usd,
            'price': final_usd,
            # 海托品的报名价本来就是韩币，折美金只为方便算，原值必须留着可核对
            'signup_src': signup_raw if signup_raw is not None else '',
            'final_src': final_raw if final_raw is not None else '',
            'krw_rate': rate if is_krw else '',
            'src_row': src_row,          # 源表 Excel 行号，改表时直接定位
            'subsidy_usd': sub_usd,
            'supply_type': supply,
            'channel': carry['channel'],
            'manager': carry['manager'],
            'src_currency': cur,
            'flag': '；'.join(x for x in notes if x),
            'raw_val': str(g(r, 'final_raw') or '').strip(),
        })
    return recs


def aggregate(recs, warn):
    """同款汇聚：**主键 = 承接ID(商品ID) + SKU选项**（用户 2026-12 定的口径）。
      承接SKU ID 不参与汇聚——底表里它有错：同一个 SKU ID 会挂在多个商品ID 下，
      还有"1ram / 2rams""white / 2 pcs"这种不同规格共用同一个 SKU ID 的，
      按 SKU ID 合并会把两档价拼成一条假低价。
      同键多行 → 取最低到手价，两价成对取自同一行；价差 >GAP_ALERT 标存疑；
      同键但报名价不一（>1%）→ 判定为不同档，单列标注，不静默合并。"""
    groups, solo = {}, []
    for rec in recs:
        ids = rec.get('sku_ids') or ([re.sub(r'\D', '', rec['sku_id'] or '')]
                                     if len(re.sub(r'\D', '', rec['sku_id'] or '')) >= 10 else [])
        rec['sku_ids'] = ids
        pid = str(rec['product_id'] or '').strip()
        if pid.isdigit():
            key = ('pid', rec['period'], pid, re.sub(r'\s+', '', rec['sku_raw']).lower())
        elif len(ids) == 1:
            key = ('sku', rec['period'], ids[0], '')
        else:
            solo.append(rec)
            continue
        groups.setdefault(key, []).append(rec)

    # SKU ID 串行检测：同一个承接SKU ID 出现在多个商品ID 下 → 源表填错，标出来好去改表
    sid_pids = collections.defaultdict(set)
    for rec in recs:
        if rec['product_id']:
            for one in rec.get('sku_ids') or []:
                sid_pids[one].add(str(rec['product_id']).strip())
    bad_sid = {s for s, v in sid_pids.items() if len(v) > 1}

    out = []
    for key, grp in groups.items():
        # 美金行优先（同一 SKU 常被同时记韩币/美金两行，取美金口径）
        usd = [x for x in grp if x['src_currency'] == 'USD' and x['price'] is not None]
        pool = usd or [x for x in grp if x['price'] is not None] or grp
        priced = [x for x in pool if x['price'] is not None]
        chosen = min(priced, key=lambda x: x['price']) if priced else pool[0]
        row = dict(chosen)
        row['n_dup'] = len(grp)
        flags = [f for f in (row.get('flag') or '').split('；') if f]
        if len(grp) > 1 and len({x['src_currency'] for x in grp}) > 1:
            # 取美金口径，但同组的韩币原值不能丢 —— 海托品本来就是韩币报名价，要能回查
            twins = [f"{x['period']}第{x['src_row']}行 ₩{x['final_src']:,.0f}"
                     for x in grp if x['src_currency'] == 'KRW' and x['final_src'] != '']
            flags.append('美金/韩币双记，取美金口径'
                         + (f'（韩币原值 {"、".join(twins)}）' if twins else ''))
        if len(priced) > 1:
            lo = min(x['price'] for x in priced)
            hi = max(x['price'] for x in priced)
            gap = (hi - lo) / lo if lo else 0.0
            if gap > GAP_ALERT:
                flags.append(f'同款{len(priced)}行价差{gap * 100:.1f}%存疑')
                warn.append(f'{key[1]} {key[0]}:{len(priced)}行到手价 ${lo:.2f}~${hi:.2f}')
        sus = [x['signup_price'] for x in grp if x['signup_price'] is not None]
        if len(sus) > 1 and (max(sus) - min(sus)) / max(sus) > GAP_ALERT:
            tiers = ' / '.join(f'${v:g}' for v in sorted(set(round(v, 2) for v in sus)))
            flags.append(f'同键{len(grp)}行报名价不一({tiers})，疑不同档')
        if any(one in bad_sid for one in row.get('sku_ids') or []):
            flags.append('承接SKU ID跨多个商品ID，源表疑填错')
        row['flag'] = '；'.join(flags)
        # 选项文本取最长的那个（同 SKU 多种写法，留信息量最大的一条供匹配用）
        best_opt = max((x['sku_raw'] for x in grp), key=len, default='')
        if len(best_opt) > len(row['sku_raw']):
            row['sku_raw'] = best_opt
        out.append(row)

    for rec in solo:
        rec['n_dup'] = 1
        rec.setdefault('flag', '')
        out.append(rec)
    if bad_sid:
        warn.append(f'承接SKU ID 跨商品ID（源表疑填错）：{len(bad_sid)} 个，已逐行标注')
    return out


def build(xlsx_path, csv_out=CSV_OUT, verbose=True):
    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    warn = []
    recs = []
    for name in wb.sheetnames:
        period = re.sub(r'\s+', '', name)
        recs.extend(read_sheet(wb[name], period, warn))
    agg = aggregate(recs, warn)
    agg.sort(key=lambda r: (PERIOD_ORDER.index(r['period'])
                            if r['period'] in PERIOD_ORDER else 99, r['std_name']))

    df = pd.DataFrame(agg)
    for c in OUT_COLS:
        if c not in df.columns:
            df[c] = ''
    stats = SG.group_rows(df) if len(df) else {}
    df = df[OUT_COLS]
    df.to_csv(csv_out, index=False, encoding='utf-8')

    if verbose:
        print(f'✅ 底表已生成 → {csv_out}')
        print(f'   原始行 {len(recs)} → 汇聚后 {len(df)} 行 | 期次 {sorted(set(df["period"]))}')
        if stats:
            cov = df.groupby('sku_group_id')['period'].nunique()
            print(f'   SKU维度归一：可解析选项 {stats["选项可解析"]}/{stats["rows"]} 行 | '
                  f'严格同款簇 {stats["严格同款簇"]}（跨≥2期 {int((cov >= 2).sum())}、'
                  f'4期齐 {int((cov == 4).sum())}）| 同规格簇 {stats["同规格簇"]} | '
                  f'商品簇 {stats["商品簇"]}')
            flat = df[df['opt_canon'] == SG.NO_INFO_LABEL]
            fcov = flat.groupby('sku_group_id')['period'].nunique()
            multi = set(fcov[fcov >= 2].index)
            print(f'   无SKU选项/占位值 → 按商品名成链：{stats["按商品名成链的行"]} 行、'
                  f'{flat["product_id"].nunique()} 个商品（跨≥2期的链 {len(multi)} 条，'
                  f'涉及 {int(flat["sku_group_id"].isin(multi).sum())} 行）')
        for p in PERIOD_ORDER:
            sub = df[df['period'] == p]
            if sub.empty:
                continue
            print(f'   {p:8s} 同款行 {len(sub):5d} | 商品 {sub["std_name"].nunique():4d} '
                  f'| 报名价覆盖 {sub["signup_price"].notna().mean() * 100:5.1f}% '
                  f'| 到手价覆盖 {sub["price"].notna().mean() * 100:5.1f}% '
                  f'| 带标注 {(sub["flag"].astype(str) != "").sum():3d}')
        if warn:
            print(f'   ⚠ 折算/存疑提示 {len(warn)} 条，前 8 条：')
            for w in warn[:8]:
                print('      ', w)
    return df


if __name__ == '__main__':
    path = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_XLSX
    if not Path(path).exists():
        raise SystemExit(f'Excel 不存在：{path}\n（先在钉钉把「大促历史价格底表汇总」导出为 xlsx）')
    build(path)
