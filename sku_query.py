"""
SKU 历史价 · 查询层
──────────────────────────────────────────────
把 sku_detail.csv 底表加载成"按标准商品名聚合"的商品对象，
对输入行 (商品ID / 商品名称 / sku选项) 做：
  1) 候选粗筛（ID命中 + 名称模糊Top）
  2) 选同款商品（只认 承接ID(商品ID) + 商品名；SKU ID/SKU 选项不参与选品）
     ↑ 底表的【承接SKU ID】有错（同一 SKU ID 挂多个商品ID、不同规格共用一个 ID），
       一律不采信，跨期与同期都按 承接ID + SKU选项 汇聚
  3) 在该商品内，按期次挑出"型号最贴合输入SKU"的那一行
     → 成对取该行的【报名价 + 到手价】（分开取会拼出假价格）
  4) 输出 4 期双价 + 匹配度 + 等级 + 人话依据

底表来源：钉钉在线表格「大促历史价格底表汇总」→ sku_ingest.py 清洗汇聚 → sku_detail.csv
"""

from functools import lru_cache
from pathlib import Path

import pandas as pd
from rapidfuzz import process, fuzz

import sku_group as SG
import sku_matcher as M

_HERE = Path(__file__).parent
# 纯文本底表：GitHub 网页端不接受二进制 .db，底表统一走 sku_detail.csv。
CSV_PATH = next((str(p) for p in [_HERE / 'sku_detail.csv', Path('sku_detail.csv')] if p.exists()), None)

_NAME_CANDIDATES = 15  # 名称粗筛保留的候选数

TEXT_COLS = ['period', 'std_name', 'product_id', 'sku_id', 'sku_raw',
             'supply_type', 'channel', 'manager', 'src_currency',
             'signup_src', 'final_src', 'krw_rate', 'src_row', 'flag', 'raw_val',
             'opt_canon', 'opt_extra']
GROUP_COLS = ['sku_group_id', 'spec_group_id']
PRICE_COLS = ['signup_price', 'price', 'subsidy_usd']


def _read_detail_frame() -> pd.DataFrame:
    if not CSV_PATH:
        raise FileNotFoundError(
            '找不到底表 sku_detail.csv：请先在钉钉导出「大促历史价格底表汇总」，'
            '跑 `python3 sku_ingest.py <xlsx路径>` 生成，再把 csv 上传到程序目录')
    df = pd.read_csv(CSV_PATH, dtype=str).fillna('')
    for c in TEXT_COLS:
        if c not in df.columns:
            df[c] = ''
    for c in PRICE_COLS:
        df[c] = pd.to_numeric(df[c], errors='coerce') if c in df.columns else pd.NA
    df['n_dup'] = (pd.to_numeric(df['n_dup'], errors='coerce')
                   if 'n_dup' in df.columns else pd.Series([1] * len(df))).fillna(1).astype(int)
    df['product_id'] = df['product_id'].apply(M.norm_id)
    df['period'] = df['period'].apply(lambda v: M.PERIOD_MAP.get(str(v).strip(), str(v).strip()))
    df['sku_raw'] = df['sku_raw'].fillna('')
    # 同款簇 ID：底表 csv 里已带（sku_ingest 生成）。缺失时现算，
    # 保证旧 csv 也能直接上页面，不用重跑入库。
    if not set(GROUP_COLS).issubset(df.columns):
        import sku_group as SG
        SG.group_rows(df)
    for c in GROUP_COLS:
        df[c] = (pd.to_numeric(df[c], errors='coerce')
                 if c in df.columns else pd.Series([0] * len(df))).fillna(0).astype(int)
    return df


def load_detail() -> pd.DataFrame:
    """加载 SKU 底表（纯文本 CSV）。"""
    df = _read_detail_frame()
    # 预拆选项，避免重复计算
    df['options'] = df['sku_raw'].apply(M.split_sku_options)
    return df


def build_products(df: pd.DataFrame):
    """
    商品对象聚合主键 = 承接ID(商品ID)。
      新底表 2926 行，仅 1 行无有效承接ID，且 ID 跨期能连上（323 个商品有≥2期历史），
      而「标准商品名」各期由不同对接人手写，按名聚只能连出 1 个 4 期商品 → 轨迹会被拆断。
      换链接（同名挂多个 ID）→ 用并查集并成同一个商品（23 个商品被并）。
    """
    pids = [p for p in df['product_id'].unique() if p]
    parent = {p: p for p in pids}

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    # 名称键只取首行再归一：各期手写的名称常只差一个不换行空格/标点/大小写，
    # 而且名字下面常跟运营批注（`8月到手价:59.41`），按整名分组会把同一个商品的
    # 两个承接ID 拆成两个簇（实测 LINGBAO K108 Pro、YZ 테슬라 매트 就是这样）
    named = df[df['product_id'] != ''].assign(_nk=df['std_name'].map(M.name_key))
    for ids in named.groupby('_nk')['product_id'].unique():
        ids = [i for i in ids if i]
        for other in ids[1:]:
            a, b = find(ids[0]), find(other)
            if a != b:
                parent[b] = a

    clusters = {}
    for p in pids:
        clusters.setdefault(find(p), []).append(p)

    # 展示名取"最近一期"里写得最长的那个（各期名称写法不同，取最新的更贴近当前商品页）
    def latest_name(g):
        order = {p_: i for i, p_ in enumerate(M.PERIODS)}
        last = max(g['period'], key=lambda x: order.get(x, -1))
        return max(g[g['period'] == last]['std_name'].unique(), key=len)

    products = []
    for root, group in clusters.items():
        g = df[df['product_id'].isin(group)]
        names = list(dict.fromkeys(g['std_name'].tolist()))
        opts_all = [o for opts in g['options'] for o in (opts or [])]
        products.append({
            'std_name': latest_name(g),
            'names': names,
            'ids': set(group),
            'shoe': M.is_shoe(' '.join(names), opts_all),
            'rows': g,
        })
    # 无 ID 的兜底行（正常不会出现在新底表里）：按商品名聚
    for std_name, g in df[df['product_id'] == ''].groupby('std_name', sort=False):
        opts_all = [o for opts in g['options'] for o in (opts or [])]
        products.append({'std_name': std_name, 'names': [std_name], 'ids': set(),
                         'shoe': M.is_shoe(std_name, opts_all), 'rows': g})
    return products


@lru_cache(maxsize=1)
def get_cached_products():
    """进程级缓存：底表只解析一次，全站所有会话共享（只读，不修改）。
    避免每次点「开始匹配」都重读 CSV + 重拆 SKU 选项，多人并发时显著降 CPU。
    返回 (底表, 商品列表, (别名norm列表, 别名→商品下标))。"""
    detail = load_detail()
    products = build_products(detail)
    alias_keys, alias_owner = [], []
    for i, p in enumerate(products):
        for n in p['names']:
            alias_keys.append(M.norm_text(n))
            alias_owner.append(i)
    return detail, products, (alias_keys, alias_owner)


def search_products(keyword: str, limit: int = 40):
    """商品档案用：手动输入商品名/商品ID，返回底表里匹配到的商品（按相似度降序）。
    纯文本包含优先（小二习惯用品牌词/型号词搜），再补模糊相似。"""
    detail, products, name_pool = get_cached_products()
    kw = str(keyword or '').strip()
    if not kw:
        return []
    kwn = M.norm_text(kw)
    hits = {}
    if kwn.isdigit():                       # 直接填了商品ID
        for p in products:
            if kwn in p['ids']:
                hits[id(p)] = (100.0, p)
    if not hits:
        low = kwn.lower()
        for p in products:
            if any(low in M.norm_text(n).lower() for n in p['names']):
                hits[id(p)] = (99.0, p)
    if name_pool:
        alias_keys, alias_owner = name_pool
        for _, sc, idx in process.extract(kwn, alias_keys, scorer=fuzz.token_set_ratio,
                                          limit=limit * 3):
            if sc < 55:
                continue
            p = products[alias_owner[idx]]
            if sc > hits.get(id(p), (0, None))[0]:
                hits[id(p)] = (sc, p)
    out = [v[1] for v in sorted(hits.values(), key=lambda x: -x[0])][:limit]
    return out


def _row_pair(r):
    """成对取该行的 (报名价, 到手价)。两价来自同一行，绝不分开取。"""
    sp = r['signup_price'] if pd.notna(r['signup_price']) else None
    fp = r['price'] if pd.notna(r['price']) else None
    return sp, fp


def _mk(period, row, verdict, hard=None, soft=None, sku_score=None):
    sp, fp = _row_pair(row)
    try:
        n_dup = int(row['n_dup'])
    except (TypeError, ValueError):
        n_dup = 1
    return {
        'signup': sp, 'price': fp,
        # take 但该行没有到手价 → 实际没取到价；ref/nomatch 只是给参照，保留原判
        'verdict': verdict if (verdict != 'take' or fp is not None) else 'novalue',
        'hard': hard or [], 'soft': soft or [],
        'sku_raw': row['sku_raw'], 'ref_row': None, 'sku_score': sku_score,
        'grouped': False, 'group_flat': False,
        'n_dup': n_dup,
        'flag': row.get('flag') or '',
        # 海托品韩币报名价：折美金展示，原值与源表行号一并带出便于回查
        'src': ('KRW' if row.get('src_currency') == 'KRW' else ''),
        'signup_src': row.get('signup_src') or '', 'final_src': row.get('final_src') or '',
        'krw_rate': row.get('krw_rate') or '', 'src_row': row.get('src_row') or '',
    }


def _row_dim_verdict(in_dims, row_options, strict_mod=False):
    """输入维度 vs 底表某行各选项：取差异最小的一组 (hard, soft)。"""
    if in_dims is None or not row_options:
        return [], []
    best = None
    for co in row_options:
        hard, soft = M.dim_diffs(in_dims, M.extract_dims(co), strict_mod=strict_mod)
        key = (len(hard), len(soft))
        if best is None or key < best[0]:
            best = (key, hard, soft)
    return best[1], best[2]


def _ambiguous_dim(pr):
    """输入没写规格时：该期各行之间某影响单价的维度取值不一 → 无法代运营选择，判参照。"""
    opts_all = [o for opts in pr['options'] for o in (opts or [])]
    # mod 特殊：一方有 Pro、一方无，也算取值不一（None 会被通用循环漏掉）
    if 'mod' in M.AMBIGUOUS_DIMS and M.mod_varies(opts_all):
        return 'mod'
    for dim in M.AMBIGUOUS_DIMS:
        if dim == 'mod':
            continue
        vals = set()
        for opts in pr['options']:
            for o in opts:
                v = M.extract_dims(o).get(dim)
                if v:
                    vals.add(v)
        if len(vals) > 1:
            return dim
    return None


def _kuan_list(pr):
    """当期各档（按到手价升序）。没写规格又不给价时，得把每一档都列出来，
    只报一个最低价运营没法挑。"""
    priced = pr.dropna(subset=['price'])
    return priced.sort_values('price') if not priced.empty else None


def _lowest(fr):
    """同期同簇取最低到手价，但兜底价排在所有真价后面。
    兜底价 = 报名价，它不是页面上真出现过的到手价；同簇同期只要有真价，就不能拿它比高低，
    否则别档报名价更低时会取到一个底表里根本不存在的价。全是兜底价时才用兜底价。"""
    priced = fr.dropna(subset=['price'])
    if priced.empty:
        return None
    fb = priced['flag'].fillna('').str.contains(SG.FALLBACK_MARK).astype(int)
    return priced.assign(_fb=fb).sort_values(['_fb', 'price']).iloc[0]


def _ambiguous_kuan(pr):
    """没写规格时退一步按成簇结果看：该期有 ≥2 个严格同款簇、到手价差 >1% → 不知道运营
    要哪一档，不能代她取最低价。比 _ambiguous_dim 靠得住：extract_dims 抽不出 30L/256G/
    1-pack/84Key/材质 这些写法，成簇用的归一签名能分开。同簇同价多行（重复挂牌）不算。
    命中返回当期各档，否则 None。"""
    rows = _kuan_list(pr)
    if rows is None:
        return None
    per_grp = rows.groupby('sku_group_id')['price'].min()
    if len(per_grp) < 2:
        return None
    lo, hi = per_grp.min(), per_grp.max()
    if lo <= 0 or (hi - lo) / lo <= 0.01:
        return None
    return rows


def _dim_varies(prod_rows, dim) -> bool:
    """该商品的选项里某个 NOMATCH 维度是否有>1种取值（"未标注"也算一种取值）。"""
    vals = set()
    for opts in prod_rows['options']:
        for o in (opts or []):
            v = M.extract_dims(o).get(dim)
            if dim == 'mod':
                vals.add(frozenset(v) if v else frozenset())
            else:
                vals.add(str(v).lower() if v is not None else '__none__')
    return len(vals) > 1


def _dim_present(prod_rows, dim, iv) -> bool:
    """该商品是否至少有一行选项的该维度值 == 输入值 iv。"""
    for opts in prod_rows['options']:
        for o in (opts or []):
            rv = M.extract_dims(o).get(dim)
            if dim == 'mod':
                if (frozenset(rv) if rv else frozenset()) == (frozenset(iv) if iv else frozenset()):
                    return True
            elif rv is not None and str(rv).lower() == str(iv).lower():
                return True
    return False


def _period_cnt(rows) -> int:
    return int(rows['period'].nunique()) if len(rows) else 0


def _anchor_group(prod_rows, input_sku):
    """输入 SKU 归一后对上底表的严格同款簇 → 返回该簇 group_id，作为跨期取价的锚点。

      输入写的是占位值（`单一sku` / `단일옵션` / `/`）或整品都没写 SKU 时，
      走「按商品名成链」：底表里同样没信息的那些行已被并成一个簇（用户 2026-12 口径）。
      输入留空但该品其实分了 SKU → 不抢锚点，仍按「当期最低价 / 规格不一给参照」原判。
      只有跨≥2期的簇才配当锚点，否则各期仍用逐期模糊命中。
    """
    if 'sku_group_id' not in prod_rows.columns or 'opt_canon' not in prod_rows.columns:
        return None
    _, dims = SG.canon_option(input_sku)
    flat = prod_rows[prod_rows['opt_canon'] == SG.NO_INFO_LABEL]
    if SG.is_no_info(dims):
        if _period_cnt(flat) < 2:
            return None
        by_name = bool(str(input_sku or '').strip()) or len(flat) == len(prod_rows)
        return int(flat['sku_group_id'].iloc[0]) if by_name else None
    canon = SG._sig_of(dims)
    if not canon:
        return None
    hit = prod_rows[prod_rows['opt_canon'] == canon]
    if hit.empty:
        return None
    gid = int(hit['sku_group_id'].iloc[0])
    return gid if _period_cnt(prod_rows[prod_rows['sku_group_id'] == gid]) >= 2 else None


def _group_period_picks(prod_rows, gid):
    """按同款簇直接摊四期（商品档案选中某个 SKU 簇时用，不再走逐期模糊判定）。
      簇里没有的期次 = 这个 SKU 当期没报名，留空，不用别的 SKU 的价补位。"""
    out = {}
    g = prod_rows[prod_rows['sku_group_id'] == gid]
    for period in M.PERIODS:
        gp = g[g['period'] == period]
        if gp.empty:
            continue
        priced = gp.dropna(subset=['price'])
        row = (priced if len(priced) else gp).sort_values('price').iloc[0]
        out[period] = _mk(period, row, 'take')
        out[period]['grouped'] = True
    return out


def _pick_period_price(prod_rows, input_sku, shoe=False):
    """
    在选中商品内，按期次取双价：
      - 鞋类（用户规则：商品名一样即同款）→ 不看 SKU 维度，当期取最低到手价那一行的成对价
      - SOFT 差异（颜色/尺码/同底型号后缀）→ 照常取价，verdict=take
      - REF 差异（数量/容量/瓦数/电压）→ 同款不同规格，不取价，verdict=ref（给参照）
      - NOMATCH 差异（Pro/Plus修饰词、长度、底型号）→ 明显不是同商品，verdict=nomatch
      - 无输入SKU：取当期最低价；但若该期影响单价的维度取值不一 → verdict=ref
    返回 {period: {signup, price, verdict, hard, soft, sku_raw, ref_row, sku_score, n_dup, flag}}
    """
    out = {}
    in_opts = M.split_sku_options(input_sku)
    have_sku = bool(in_opts) and not shoe
    in_dims = M.extract_dims(' '.join(in_opts)) if have_sku else None
    anchor = None if shoe else _anchor_group(prod_rows, input_sku)
    # 锚点是「无SKU选项·按商品名成链」那一簇 → 依据里要说清是按商品名连的，不是靠规格
    anchor_flat = bool(anchor is not None and 'opt_canon' in prod_rows.columns
                       and str(prod_rows.loc[prod_rows['sku_group_id'] == anchor,
                                             'opt_canon'].iloc[0]).strip() == SG.NO_INFO_LABEL)
    all_opts = [o for opts in prod_rows['options'] for o in (opts or [])]
    strict_mod = M.mod_varies(all_opts)   # 该商品是否真的区分 Pro/非Pro
    # 产品级闸门：输入指定的 Pro/长度/底型号，商品确实区分该维度、却没有任何一行匹配
    # → 明显不是同款，整行判型号不符（避免某期空白选项误取价）
    gate_dim = None
    if have_sku:
        for dim in M.NOMATCH_DIMS:
            iv = in_dims.get(dim)
            if not iv:
                continue
            if _dim_varies(prod_rows, dim) and not _dim_present(prod_rows, dim, iv):
                gate_dim = dim
                break

    for period in M.PERIODS:
        pr = prod_rows[prod_rows['period'] == period]
        if pr.empty:
            continue
        low_row = _lowest(pr)
        if low_row is None:                       # 整期都没到手价，只能拿报名价那行兜着
            low_row = pr.iloc[0]

        # 鞋类：SKU 维度不参与判定，直接当期最低价成对取
        if shoe:
            out[period] = _mk(period, low_row, 'take')
            continue

        # 同款簇锚点：该期有簇内行 → 直接取簇内最低，跨期链不被各期写法差异拆断
        if anchor is not None:
            grp = pr[pr['sku_group_id'] == anchor]
            if len(grp):
                pick = _lowest(grp)
                if pick is None:
                    pick = grp.iloc[0]
                out[period] = _mk(period, pick, 'take')
                out[period]['grouped'] = True
                out[period]['group_flat'] = anchor_flat
                continue

        if gate_dim:
            out[period] = _mk(period, low_row, 'nomatch', hard=[gate_dim])
            continue

        if not have_sku:
            amb = _ambiguous_dim(pr)
            if amb:
                alt = _kuan_list(pr)
            else:
                alt = _ambiguous_kuan(pr)
            if amb or alt is not None:
                out[period] = _mk(period, low_row, 'ref', hard=[amb or 'multi'])
                out[period]['ref_row'] = low_row
                out[period]['alt_rows'] = alt
            else:
                out[period] = _mk(period, low_row, 'take')
            continue

        take_best, ref_best, nomatch_best = None, None, None
        for _, row in pr.iterrows():
            hard, soft = _row_dim_verdict(in_dims, row['options'], strict_mod=strict_mod)
            sim = M.sku_similarity(input_sku, row['options'])
            sc = sim['score'] if sim['score'] is not None else -1
            if not hard:
                if take_best is None or sc > take_best['sc']:
                    take_best = {'sc': sc, 'row': row, 'soft': soft}
            elif any(k in M.NOMATCH_DIMS for k in hard):
                # 含 Pro/长度/底型号 差异 → 明显不是同商品，不取价也不给参照
                if nomatch_best is None or sc > nomatch_best['sc']:
                    nomatch_best = {'sc': sc, 'row': row, 'hard': hard}
            else:
                # 仅 数量/容量/瓦数/电压 差异 → 同款不同规格，给参照
                if ref_best is None or sc > ref_best['sc']:
                    ref_best = {'sc': sc, 'row': row, 'hard': hard}

        if take_best:
            out[period] = _mk(period, take_best['row'], 'take', soft=take_best['soft'],
                              sku_score=take_best['sc'])
        elif ref_best:
            out[period] = _mk(period, ref_best['row'], 'ref', hard=ref_best['hard'],
                              sku_score=ref_best['sc'])
            out[period]['ref_row'] = ref_best['row']
        elif nomatch_best:
            out[period] = _mk(period, nomatch_best['row'], 'nomatch',
                              hard=nomatch_best['hard'], sku_score=nomatch_best['sc'])
    return out


def match_one(input_id, input_name, input_sku, products, name_pool):
    """匹配单行，返回结果字典。name_pool = (别名norm列表, 别名→商品下标)。"""
    input_id = M.norm_id(input_id)
    input_name = '' if input_name is None else str(input_name).strip()

    # ── 候选粗筛 ──
    cand_idx = set()
    if input_id:
        for i, p in enumerate(products):
            if input_id in p['ids']:
                cand_idx.add(i)
    if input_name and name_pool:
        alias_keys, alias_owner = name_pool
        hits = process.extract(M.norm_text(input_name), alias_keys,
                              scorer=fuzz.token_set_ratio,
                              limit=_NAME_CANDIDATES * 3)
        for _, score, idx in hits:
            if score >= 45:
                cand_idx.add(alias_owner[idx])
    if not cand_idx:
        return {'matched': False}

    # ── 选同款商品：只认【商品ID】+【商品名称】，SKU 不参与选品 ──
    #    名称是门槛：ID没命中时，商品名相似度必须≥NAME_GATE 才算同款；
    #    名称不够像 → 直接淘汰，SKU再一致也不采纳（避免本末倒置）。
    best = None
    for i in cand_idx:
        p = products[i]
        id_hit = bool(input_id) and input_id in p['ids']
        # 各期名称写法不同，取"最像的那个别名"来评分（否则历史期的名字会把分数拖低）
        nmsc, nmatch = 0.0, ''
        if input_name:
            for n in p['names']:
                s = M.name_similarity(input_name, n)
                if s > nmsc:
                    nmsc, nmatch = s, n
        # 门槛：ID命中 或 名称高相似，二者都不满足则跳过
        if not id_hit and nmsc < M.NAME_GATE:
            continue
        # 排序键：ID命中优先，其次名称相似度
        sel = (1 if id_hit else 0, nmsc)
        if best is None or sel > best['sel']:
            best = {'idx': i, 'product': p, 'sel': sel, 'id_hit': id_hit,
                    'name_score': nmsc, 'name_match': nmatch}

    if best is None:
        return {'matched': False}

    p = best['product']
    id_hit = best['id_hit']

    # ── 按期取双价（鞋类旁路 SKU 维度） ──
    period_price = _pick_period_price(p['rows'], input_sku, shoe=p['shoe'])

    verdicts = [v.get('verdict') for v in period_price.values()]
    if 'take' in verdicts:
        conclusion = '取到价'
    elif any(v == 'ref' for v in verdicts):
        conclusion = '仅参照'
    elif any(v == 'nomatch' for v in verdicts):
        conclusion = '型号不符'
    else:
        conclusion = '无价'

    score = M.match_score(id_hit, best['name_score'])
    g = M.grade(id_hit, best['name_score'])

    # ── 依据（人话） ──
    reasons = []
    if id_hit:
        reasons.append('商品ID完全一致')
    elif input_id:
        reasons.append(f"商品ID未命中，靠商品名匹配到同款（底表用过ID：{'/'.join(sorted(p['ids'])) or '无'}）")
    else:
        reasons.append('无商品ID，靠商品名匹配')
    reasons.append(f"商品名相似 {best['name_score']:.0f}%")
    if len(p['names']) > 1:
        reasons.append(f"该商品历史共挂 {len(p['ids'])} 个ID/{len(p['names'])} 种写法")
    if p['shoe']:
        reasons.append('鞋类：按规则只看商品名同款，尺码/颜色/货号不影响取价，各期取当期最低价')

    soft_dims, ref_dims, nomatch_dims, ref_parts, dup_notes = [], [], [], [], []
    g_cnt = sum(1 for v in period_price.values() if v.get('grouped'))
    gf_cnt = sum(1 for v in period_price.values() if v.get('group_flat'))
    if g_cnt:
        if gf_cnt == g_cnt:
            reasons.append(f'该品各期都没写有效SKU选项 → 按商品名成同款链，'
                           f'{g_cnt}/{len(M.PERIODS)} 期连上，各期取当期最低价')
        else:
            reasons.append(f'SKU维度归一命中同款簇，{g_cnt}/{len(M.PERIODS)} 期连成同一条链'
                           + (f'（其中 {gf_cnt} 期走「无SKU选项·按商品名」那条链）' if gf_cnt else ''))
    for period in M.PERIODS:
        v = period_price.get(period)
        if not v:
            continue
        if v['verdict'] == 'take':
            for k in v['soft']:
                if M.DIM_LABEL[k] not in soft_dims:
                    soft_dims.append(M.DIM_LABEL[k])
        elif v['verdict'] == 'ref':
            for k in v['hard']:
                if M.DIM_LABEL[k] not in ref_dims:
                    ref_dims.append(M.DIM_LABEL[k])

            def _part(per, raw, sv, pv):
                return (f'{per}→底表选项『{raw}』'
                        + (f' 报名${float(sv):.2f}' if sv is not None and pd.notna(sv) else '')
                        + (f' 到手${float(pv):.2f}' if pv is not None and pd.notna(pv) else ''))

            alts = v.get('alt_rows')
            if alts is not None:
                # 同期这个承接ID下有多个不同款 → 一档一行列全，让运营自己指认要哪个。
                # 按同款簇去重：同一档在底表常有几种写法（1TB / SSD容量=1TB / 空白），
                # 价一样，逐条列只会刷屏。代表行取写法最长的那条，别拿空白当档名。
                rep = {}
                for _, ar in alts.iterrows():
                    gid = ar.get('sku_group_id')
                    key = gid if pd.notna(gid) else ('p', round(float(ar['price']), 2))
                    raw = str(ar['sku_raw']).replace('\n', ' ').strip()
                    if key not in rep or len(raw) > len(rep[key][0]):
                        rep[key] = (raw, ar)
                for raw, ar in sorted(rep.values(), key=lambda t: float(t[1]['price'])):
                    ref_parts.append(_part(period, raw or '（底表空白）',
                                           ar['signup_price'], ar['price']))
            else:
                rp = v['ref_row']
                ref_parts.append(_part(period, v['sku_raw'],
                                       rp['signup_price'] if rp is not None else None,
                                       rp['price'] if rp is not None else None))
        else:  # nomatch：明显不是同商品，不取价、不给参照
            for k in v['hard']:
                if M.DIM_LABEL[k] not in nomatch_dims:
                    nomatch_dims.append(M.DIM_LABEL[k])
        if v.get('flag'):
            dup_notes.append(f'{period}:{v["flag"]}')
    if soft_dims:
        reasons.append(f"{'/'.join(soft_dims)}不同（不影响单价），照常取价")
    if ref_dims:
        reasons.append(f"⚠ {'/'.join(ref_dims)}不同（影响单价），不取价，见参照信息供运营判断")
    if nomatch_dims:
        reasons.append(f"⛔ {'/'.join(nomatch_dims)}不同——判定不是同款，不取价也不给参照")
    if dup_notes:
        reasons.append('底表口径提示：' + '；'.join(dup_notes[:4]))
    ref_info = '；'.join(ref_parts)

    return {
        'matched': g != '未匹配',
        'grade': g,
        'score': score,
        'conclusion': conclusion,
        'ref_info': ref_info,
        'std_name': p['std_name'],
        'matched_ids': '/'.join(sorted(p['ids'])),
        'is_shoe': p['shoe'],
        'period_price': period_price,
        'reason': '；'.join(reasons) if reasons else '—',
        'id_hit': id_hit, 'name_score': best['name_score'],
        'grouped': g_cnt, 'group_flat': gf_cnt,
    }


def _money(v):
    return round(float(v), 2) if v is not None and pd.notna(v) else None


def _hit_how(res):
    """命中方式一栏：同款链是「SKU归一」连的还是「无SKU选项·按商品名」连的，要分清。"""
    if res.get('is_shoe'):
        how = '鞋类·商品名同款'
    elif res['id_hit']:
        how = '承接ID+商品名'
    else:
        how = '商品名模糊'
    g = res.get('grouped') or 0
    if g:
        gf = res.get('group_flat') or 0
        n = len(M.PERIODS)
        how += ('·按商品名成链' if gf == g else '·SKU归一') + f'{g}/{n}期'
        if 0 < gf < g:
            how += f'（含按商品名{gf}期）'
    return how


def match_batch(df_input: pd.DataFrame, col_id, col_name, col_sku):
    """
    批量匹配。df_input 至少含 col_id/col_name/col_sku 之一（列名由调用方传入）。
    col_id = 承接ID(商品ID)，是唯一起作用的身份列；【承接SKU ID】不再作为入参——
    底表里它有错（同一 SKU ID 挂多个商品ID），同款一律按 承接ID + SKU选项 汇聚。
    返回结果 DataFrame（原列 + 4期【报名价+到手价】成对列 + 匹配度/等级/依据/命中信息）。
    """
    detail, products, name_pool = get_cached_products()

    def _clean(v):
        if v is None:
            return ''
        s = str(v).strip()
        return '' if s.lower() in ('nan', 'none', 'null') else s

    def _blank(rec, why=''):
        for p_ in M.PERIODS:
            rec[f'{p_}报名价($)'] = None
            rec[f'{p_}到手价($)'] = None
        rec.update({'取价结论': '无价', '参照信息(运营判断)': '', '命中方式': why or '—',
                    '韩币原值': '', '取价源表行': ''})
        return rec

    recs = []
    for _, row in df_input.iterrows():
        iid = row.get(col_id) if col_id else ''
        iname = _clean(row.get(col_name) if col_name else '')
        isku = _clean(row.get(col_sku) if col_sku else '')
        rec = dict(row)

        # ── 新品判定 ──
        # 明确标了「新品/待生成链接」或 ID 列填了文字 → 直接判新品，不查历史。
        # 只是「承接ID留空」→ 不给死刑：先靠商品名找同款，找不到才判新品
        #（小二自己的表常漏填ID，但底表里确实有这个品的历史价）。
        is_new, new_reason, rescuable = M.is_new_product(
            iid, iname, isku, has_id_col=col_id is not None)
        if is_new and rescuable:
            iid = ''                       # 丢掉空ID，纯走名称通道
        if is_new and not rescuable:
            rec.update({'匹配等级': '新品·无历史价', '匹配度%': None, '依据': new_reason,
                        '命中标准商品名': '', '命中商品ID': ''})
            recs.append(_blank(rec, '—'))
            continue

        res = match_one(iid, iname, isku, products, name_pool)
        if not res.get('matched'):
            if is_new:                     # 缺ID + 名称也认不出 → 才落到新品
                rec.update({'匹配等级': '新品·无历史价', '匹配度%': None,
                            '依据': '承接ID为空，且底表里找不到足够相似的商品名 → 按新品处理',
                            '命中标准商品名': '', '命中商品ID': ''})
                recs.append(_blank(rec, '—'))
                continue
            rec.update({'匹配等级': '未匹配', '匹配度%': res.get('score'),
                        '依据': '底表中未找到足够相似的商品',
                        '命中标准商品名': '', '命中商品ID': ''})
            recs.append(_blank(rec, '未匹配'))
            continue

        pp = res['period_price']
        krw_bits, row_bits = [], []
        for p_ in M.PERIODS:
            v = pp.get(p_, {})
            take = v.get('verdict') == 'take'
            rec[f'{p_}报名价($)'] = _money(v.get('signup')) if take else None
            rec[f'{p_}到手价($)'] = _money(v.get('price')) if take else None
            if not take:
                continue
            if v.get('src') == 'KRW' and v.get('final_src'):
                try:
                    w = f'₩{float(v["final_src"]):,.0f}'
                except (TypeError, ValueError):
                    w = str(v['final_src'])
                rate = str(v.get('krw_rate') or '').strip()
                try:
                    rate = f'{float(rate):g}'
                except ValueError:
                    rate = ''
                krw_bits.append(f'{p_} {w}→${_money(v.get("price"))}'
                                + (f'(1:{rate})' if rate else ''))
            if v.get('src_row'):
                row_bits.append(f'{p_}第{v["src_row"]}行')
        rec['韩币原值'] = ' / '.join(krw_bits)
        rec['取价源表行'] = ' / '.join(row_bits)
        rec.update({
            '匹配等级': res['grade'],
            '匹配度%': res['score'],
            '依据': res['reason'],
            '命中标准商品名': res['std_name'],
            '命中商品ID': res['matched_ids'],
            '取价结论': res['conclusion'],
            '参照信息(运营判断)': res['ref_info'],
            '命中方式': _hit_how(res),
        })
        recs.append(rec)
    return pd.DataFrame(recs)
