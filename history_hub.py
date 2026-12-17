"""
大促历史价格查询 (history_hub) · 小白友好版
─────────────────────────────────────────────
内部工具风 · 三个模块：SKU批量查价 / 总览 / 商品档案

底表只有一张：钉钉在线表格「大促历史价格底表汇总」
  → sku_ingest.py 清洗汇聚 → sku_detail.csv（纯文本，GitHub 网页可直接上传）
报名价与到手价成对取自底表同一行，四期（26-3月/6月/8月/11月）都要显示。
旧的 GMV/网红库（history_data.db）与 25年11月 及更早期次已归档，本页不再读取。
"""

from io import BytesIO
from pathlib import Path

import streamlit as st
import pandas as pd

import sku_matcher as M
import sku_group as SG
import sku_query as SQ

PERIODS = M.PERIODS
PERIOD_LABEL = {p: p.replace('26-', '26年') for p in PERIODS}

_HERE = Path(__file__).parent


def _krw_src(r):
    """海托品的报名价本来就是韩币，折美金只为方便算 —— 原始 ₩ 值要留着能核对。
       美金行返回空串（原值就是美金，重复展示没意义）。"""
    if str(r.get('src_currency')) != 'KRW':
        return ''
    out = []
    for label, key in (('报名', 'signup_src'), ('到手', 'final_src')):
        v = pd.to_numeric(pd.Series([r.get(key)]), errors='coerce').iloc[0]
        if pd.notna(v) and v:
            out.append(f'{label}₩{v:,.0f}')
    if not out:
        return ''
    rate = str(r.get('krw_rate') or '').strip()
    try:
        rate = f'{float(rate):g}'
    except ValueError:
        pass
    return ' / '.join(out) + (f'（1:{rate}）' if rate else '')


# ─────────────────────────────────────────────
# 本页自制类（theme.py 管不到，因为它们是 markdown 里手写 div）
# 配色跟 theme.py 的 :root 对齐，改主色要两处一起改
# ─────────────────────────────────────────────
def inject_css():
    st.markdown("""
<style>
    /* ---------- 历史数据查询页 · 自制类 ---------- */
    .kpi{background:#fff;border:1px solid #e4e7ec;border-radius:6px;
      box-shadow:none;padding:16px 18px;height:100%;}
    .kpi .k{font-size:13px;color:#667085;font-weight:500;margin-bottom:8px;}
    /* 大数字用等宽数字：四期价格竖着比对齐，装饰字体做不到 */
    .kpi .v{font-size:28px;font-weight:600;color:#1f2328;line-height:1.2;letter-spacing:0;
      font-family:-apple-system,'PingFang SC','Microsoft YaHei',sans-serif;
      font-variant-numeric:tabular-nums;}
    .kpi .d{font-size:12px;margin-top:8px;font-weight:500;}
    .kpi .hint{font-size:12px;color:#667085;margin-top:8px;line-height:1.6;font-weight:400;}
    .up{color:#0e8459;} .down{color:#b42318;}

    .sec{font-family:-apple-system,'PingFang SC','Microsoft YaHei',sans-serif;
      font-size:17px;letter-spacing:0;color:#1f2328;font-weight:600;margin:26px 0 6px;}
    .sec-sub{font-size:13px;color:#667085;margin:0 0 12px;font-weight:400;}

    .scn{background:#fff;border:1px solid #e4e7ec;border-radius:6px;
      padding:16px 18px;height:100%;box-shadow:none;}
    .scn .e{font-size:20px;}
    .scn .t{font-size:14px;font-weight:600;color:#1f2328;margin-top:8px;}
    .scn .d{font-size:12px;color:#667085;margin-top:6px;line-height:1.6;font-weight:400;}

    .explain{font-size:13px;color:#475467;line-height:1.7;background:#f2f4f7;
      border:1px solid #e4e7ec;border-radius:6px;padding:10px 14px;margin:8px 0 14px;
      font-weight:400;}

    /* 语义标签：涨/跌靠颜色区分，不再用高饱和粉绿撞色 */
    .badge{display:inline-block;padding:2px 10px;border-radius:4px;font-size:12px;font-weight:500;
      border:1px solid transparent;box-shadow:none;}
    .b-up{background:#fdecea;color:#b42318;border-color:#f6c9c3;}
    .b-down{background:#e9f6f0;color:#0e8459;border-color:#b7e0cd;}
    .b-flat{background:#fff;color:#667085;border-color:#e4e7ec;}
    .b-info{background:#f2f4f7;color:#475467;border-color:#e4e7ec;}
</style>
""", unsafe_allow_html=True)


def _fmt_money(v):
    if v is None or pd.isna(v):
        return '-'
    return f'${v:,.2f}'


def _kpi(col, label, value, hint=''):
    col.markdown(f'<div class="kpi"><div class="k">{label}</div>'
                 f'<div class="v" style="font-size:24px">{value}</div>'
                 + (f'<div class="hint">{hint}</div>' if hint else '') + '</div>',
                 unsafe_allow_html=True)


def _supply_bucket(v) -> str:
    s = str(v or '')
    if '海托' in s or '海外托管' in s or '海托管' in s:
        return '海托'
    if '全托管' in s:
        return '全托管'
    if '半托管' in s:
        return '半托管'
    if 'pop' in s.lower():
        return 'POP/跨境POP'
    return '其他/未标'


# ─────────────────────────────────────────────
# 模块一：SKU 批量查价
# ─────────────────────────────────────────────
def _guess_col(cols, keywords):
    """按关键词猜列名，猜不到返回 None。"""
    low = {str(c).lower().replace(' ', ''): c for c in cols}
    for k in keywords:
        for lc, orig in low.items():
            if k in lc:
                return orig
    return None


_ID_KEYS = ['商品id', 'itemid', 'item_id', '承接id', '商品编号', 'pid']
_NAME_KEYS = ['商品名', '标准商品名', '品名', '名称', '标题', 'name', 'title', 'product']
_SKU_KEYS = ['sku选项', '选项', '规格', 'sku', '型号', 'spec', 'option', '颜色分类']


def _sku_template():
    return pd.DataFrame({
        '商品名称': ['AULA F108 Pro 기계식 키보드', '에디파이어 스피커',
                   'BMAI 42KM Marathon Running Shoes', '某新款收纳盒（新品）'],
        '承接ID': ['1005008489394609', '1005007612849331', '', ''],
        'SKU选项': ['F108 Pro Blue', 'White EU-Plug', '尺码=42 黑色', '白色'],
        '备注': ['型号一致才算同款', '电压不同只给参照', '鞋类只看商品名', '新品不该有历史价'],
    })


def page_sku_query():
    """SKU 历史价 · 批量模糊查（报名价 + 到手价 一起出）"""
    st.markdown('<div class="sec">🔎 SKU 批量查价</div>', unsafe_allow_html=True)

    try:
        detail = SQ.get_cached_products()[0]
    except Exception as e:  # noqa
        st.error(f'读取底表失败：{e}')
        return
    if detail is None or detail.empty:
        st.error('底表为空。请确认已把 `sku_detail.csv` 上传到程序目录'
                 '（或运行 `python3 sku_ingest.py <Excel路径>` 生成底表）。')
        return

    n_pid = detail['product_id'].astype(str).str.strip().replace('', pd.NA).nunique()
    c0a, c0b, c0c = st.columns(3)
    _kpi(c0a, '底表SKU行数', f'{len(detail):,}', '同款同期已汇聚取最低价')
    _kpi(c0b, '底表承接ID数', f'{n_pid:,}', '查价以 承接ID(商品ID) 为准')
    _kpi(c0c, '覆盖期次', f'{detail["period"].nunique()} 期',
         ' / '.join(PERIOD_LABEL.get(p, p) for p in PERIODS))

    st.markdown('<div class="explain">每行会同时给出 <b>4 期的报名价 + 到手价（共 8 列）</b>。'
                '两个价格成对取自底表同一行，不会拼出页面上不存在的假价。'
                '<br>① 填了【承接ID(商品ID)】→ 直接锁定同款；'
                '② 只有商品名 → 模糊匹配同款；两种情况都再按 SKU 选项挑对应型号的价。'
                '<br>③ 鞋类只看商品名同款，各期直接取当期最低价。'
                '<br>🧩 SKU 选项先做跨期归一（`颜色=Black` / `Black` / `검정색` / `Black,96524` 算同一个），'
                '对上的期次直接串成一条链，「命中方式」会标出靠 SKU 归一连上了几期。'
                '<br>🔗 底表该行只写了 `单一sku`／`단일 옵션`／空白（没有可用 SKU 信息）→ '
                '跟鞋类一样<b>按商品名</b>成链，各期取当期最低价。'
                '<br>⚠️ 底表的【承接SKU ID】有错（同一 SKU ID 挂在多个商品ID 下、不同规格共用一个 ID），'
                '因此<b>不参与同款判定</b>，同款一律按 承接ID + SKU选项 汇聚。</div>',
                unsafe_allow_html=True)

    tmpl = _sku_template()
    tbuf = BytesIO()
    tmpl.to_excel(tbuf, index=False)
    st.download_button('⬇️ 下载输入模板（含示例行）', tbuf.getvalue(),
                       file_name='历史价查询_输入模板.xlsx',
                       mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                       key='skq_tmpl')

    up = st.file_uploader('上传你的表格（.xlsx / .csv）', type=['xlsx', 'csv'], key='skq_up')
    if up is not None:
        try:
            df_in = pd.read_excel(up) if up.name.lower().endswith(('.xlsx', '.xls')) else pd.read_csv(up)
        except Exception as e:  # noqa
            st.error(f'读取上传文件失败：{e}')
            return
        st.caption(f'已读入 {len(df_in)} 行。')
    else:
        df_in = tmpl.copy()
        st.info('还没上传？下面先用模板里的示例行演示，可以直接点「开始匹配」看效果。')

    cols = list(df_in.columns)
    g_id = _guess_col(cols, _ID_KEYS)
    g_name = _guess_col(cols, _NAME_KEYS)
    g_sku = _guess_col(cols, _SKU_KEYS)
    opt = ['（无此列）'] + [str(c) for c in cols]

    def _idx(guess):
        return (opt.index(str(guess)) if guess is not None and str(guess) in opt else 0)

    st.markdown('<div class="sec-sub" style="margin-top:14px">确认一下列对应关系（一般会自动认好）</div>',
                unsafe_allow_html=True)
    m1, m2, m3 = st.columns(3)
    with m1:
        col_name = st.selectbox('【商品名称】对应哪列', opt, index=_idx(g_name), key='skq_cname')
    with m2:
        col_id = st.selectbox('【承接ID / 商品ID】对应哪列', opt, index=_idx(g_id), key='skq_cid')
    with m3:
        col_sku = st.selectbox('【SKU选项】对应哪列', opt, index=_idx(g_sku), key='skq_csku')

    col_name = None if col_name == '（无此列）' else col_name
    col_id = None if col_id == '（无此列）' else col_id
    col_sku = None if col_sku == '（无此列）' else col_sku

    if col_name is None and col_id is None:
        st.warning('至少要指定【商品名称】或【承接ID / 商品ID】其中一列，才能查。')
        return

    if st.button('🔍 开始匹配查价', use_container_width=True, key='skq_run'):
        with st.spinner('正在逐行匹配…'):
            out = SQ.match_batch(df_in, col_id, col_name, col_sku)
        st.session_state['skq_out'] = out

    if 'skq_out' not in st.session_state:
        return
    out = st.session_state['skq_out']
    total = len(out)
    graded = out['匹配等级'].fillna('未匹配')
    concl = out['取价结论'].fillna('无价')
    n_high = int((graded == '高').sum())
    n_mid = int((graded == '中').sum()) + int((graded == '低').sum())
    n_new = int((graded == '新品·无历史价').sum())
    n_no = int((graded == '未匹配').sum())
    n_take = int((concl == '取到价').sum())
    n_ref = int((concl == '仅参照').sum())
    n_nomatch = int((concl == '型号不符').sum())
    denom = total - n_new
    rate = n_take / denom * 100 if denom else 0

    st.markdown('<div class="sec">📊 匹配结果</div>', unsafe_allow_html=True)
    k1, k2, k3, k4, k5, k6 = st.columns(6)
    for col, lab, val, hint in [
        (k1, '匹配率', f'{rate:.0f}%', '除新品外，直接取到历史价的比例'),
        (k2, '取到价', f'{n_take}', '同款、规格不影响单价，报名价+到手价已填'),
        (k3, '仅参照', f'{n_ref}', '数量/容量/瓦数/电压不同，不取价、给参照'),
        (k4, '型号不符', f'{n_nomatch}', 'Pro/长度/底型号不同，不是同款，不取价'),
        (k5, '未匹配', f'{n_no}', '名称不够像，底表没有'),
        (k6, '新品', f'{n_new}', 'ID为空或标了新品，本就无历史价'),
    ]:
        _kpi(col, lab, val, hint)

    st.markdown(f'**等级分布**：高 {n_high} · 中/低 {n_mid}')

    # 4 期 × (报名价 + 到手价) 共 8 列，期次写成「26年3月」更好读
    price_cols = [f'{p_}{kind}($)' for p_ in PERIODS for kind in ('报名价', '到手价') if
                  f'{p_}{kind}($)' in out.columns]
    renamed = {}
    for p_ in PERIODS:
        for kind in ('报名价', '到手价'):
            c = f'{p_}{kind}($)'
            if c in out.columns:
                renamed[c] = f'{PERIOD_LABEL.get(p_, p_)}{kind}($)'
    show = [c for c in out.columns if c not in price_cols] + price_cols
    tail = [c for c in ('韩币原值', '取价源表行') if c in out.columns]
    show = [c for c in show if c not in tail] + tail
    st.dataframe(out[show].rename(columns=renamed), use_container_width=True,
                 hide_index=True, height=440)

    obuf = BytesIO()
    with pd.ExcelWriter(obuf, engine='openpyxl') as xw:
        out.to_excel(xw, index=False, sheet_name='历史价匹配结果')
    st.download_button('⬇️ 下载匹配结果 Excel（4期报名价+到手价）', obuf.getvalue(),
                       file_name='历史价_匹配结果.xlsx',
                       mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                       key='skq_dl')
    st.caption('💡 「依据」列写清了每行为什么这么判。规格差异分三档：'
               '① 颜色/尺码/型号后缀不同 → 不影响单价，照常取价；'
               '② 数量/容量(mAh)/瓦数/电压不同 → 同款但影响单价，不取价，在「参照信息(运营判断)」列给出底表SKU选项和双价供你判断；'
               '③ Pro/Plus等修饰词、长度、底型号不同 → 明显不是同款，判「型号不符」。')


# ─────────────────────────────────────────────
# 模块二：总览
# ─────────────────────────────────────────────
@st.cache_data
def _overview_frame():
    d = SQ.get_cached_products()[0].copy()
    sp = pd.to_numeric(d['signup_price'], errors='coerce')
    fp = pd.to_numeric(d['price'], errors='coerce')
    ok = sp.notna() & fp.notna() & (sp > 0) & (fp > 0)
    d['drop_pct'] = ((sp - fp) / sp * 100).where(ok)
    d['supply'] = d['supply_type'].apply(_supply_bucket)
    return d


def page_overview():
    """总览：底表健康度 + 四期报名价/到手价大盘"""
    try:
        d = _overview_frame()
    except Exception as e:  # noqa
        st.error(f'读取底表失败：{e}')
        return
    if d.empty:
        st.error('底表为空，请确认 sku_detail.csv 已上传。')
        return

    st.markdown('<div class="sec">🏠 总览</div>', unsafe_allow_html=True)
    st.markdown('<div class="explain">这张表是<b>定价的历史依据</b>：同一个品过去几期报了多少钱、'
                '最终到手多少钱、这一期双十一该不该再降。所有数字都来自钉钉'
                '「大促历史价格底表汇总」，同款按 <b>承接ID(商品ID) + SKU选项</b> 汇聚（承接SKU ID 有错，不参与判定），'
                '同期多行取最低到手价，报名价与到手价成对取自同一行。</div>',
                unsafe_allow_html=True)

    period_cnt = d.groupby('product_id')['period'].nunique()
    c1, c2, c3, c4 = st.columns(4)
    _kpi(c1, '底表SKU行数', f'{len(d):,}', '四期合计，已去重汇聚')
    _kpi(c2, '在册商品数', f'{d["product_id"].nunique():,}', '按商品ID去重')
    _kpi(c3, '4期全勤商品', f'{int((period_cnt == 4).sum()):,}', '每期都报过，轨迹最完整')
    _kpi(c4, '带口径标注的行', f'{int((d["flag"].astype(str) != "").sum()):,}',
         '币种折算/价差存疑等，见页面底部')

    # ── 各期大盘 ──
    st.markdown('<div class="sec">📈 各期报名价 / 到手价大盘</div>', unsafe_allow_html=True)
    rows = []
    for p_ in PERIODS:
        sub = d[d['period'] == p_]
        if sub.empty:
            continue
        med_s = sub['signup_price'].median()
        med_f = sub['price'].median()
        drop = sub['drop_pct'].dropna()
        rows.append({
            '期次': PERIOD_LABEL.get(p_, p_),
            '商品数': sub['product_id'].nunique(),
            'SKU行数': len(sub),
            '报名价中位数($)': round(med_s, 2) if pd.notna(med_s) else None,
            '到手价中位数($)': round(med_f, 2) if pd.notna(med_f) else None,
            '平均降幅%': round(drop.mean(), 1) if len(drop) else None,
            '降幅中位数%': round(drop.median(), 1) if len(drop) else None,
        })
    ov = pd.DataFrame(rows)
    st.dataframe(ov, use_container_width=True, hide_index=True)

    chart = ov.set_index('期次')[['报名价中位数($)', '到手价中位数($)']]
    if not chart.empty:
        st.markdown('**中位数价格走向**（美金）')
        st.line_chart(chart)

    # ── 降幅分布 ──
    st.markdown('<div class="sec">💹 到手价比报名价降了多少</div>', unsafe_allow_html=True)
    st.markdown('<div class="explain">降幅 =（报名价 − 到手价）÷ 报名价。'
                '分布越往右，说明当期补贴/优惠叠得越狠。</div>', unsafe_allow_html=True)
    bins = [0, 5, 10, 15, 20, 30, 50, 100]
    labs = ['0-5%', '5-10%', '10-15%', '15-20%', '20-30%', '30-50%', '50%+']
    cut = pd.cut(d['drop_pct'].dropna(), bins=bins, labels=labs, right=False)
    dist = cut.value_counts().reindex(labs).fillna(0).astype(int)
    st.bar_chart(pd.DataFrame({'SKU行数': dist.values}, index=dist.index))

    # ── 供给类型 / 渠道 ──
    st.markdown('<div class="sec">🧩 结构分布</div>', unsafe_allow_html=True)
    sc, ch = st.columns(2)
    with sc:
        st.markdown('**供给类型 × 期次**（SKU行数）')
        pv = d.pivot_table(index='supply', columns='period', values='product_id',
                           aggfunc='count', fill_value=0)
        pv = pv.reindex(columns=[p_ for p_ in PERIODS if p_ in pv.columns])
        pv.columns = [PERIOD_LABEL.get(c, c) for c in pv.columns]
        st.dataframe(pv, use_container_width=True)
    with ch:
        st.markdown('**报名商品数 Top10 渠道/网红**')
        top = (d.groupby('channel')['product_id'].nunique().sort_values(ascending=False)
               .head(10).rename('商品数').reset_index().rename(columns={'channel': '渠道/网红'}))
        st.dataframe(top, use_container_width=True, hide_index=True)

    # ── 数据质量 ──
    st.markdown('<div class="sec">⚠️ 数据口径提醒</div>', unsafe_allow_html=True)
    flagged = d[d['flag'].astype(str) != ''].copy()
    kinds = ('美金/韩币双记', '价差', '报名价不一', 'SKU ID跨多个商品ID', '非正数')
    cnt = {k: int(flagged['flag'].astype(str).str.contains(k).sum()) for k in kinds}
    q1, q2, q3, q4, q5 = st.columns(5)
    _kpi(q1, '海托韩币报名价行', f"{int((d['src_currency'] == 'KRW').sum())}",
         '折美金展示，₩原值与汇率已保留')
    _kpi(q2, '美金/韩币双记', f'{cnt["美金/韩币双记"]}', '同键两行，已取美金口径')
    _kpi(q3, '同款价差>1%存疑', f'{cnt["价差"]}', '已取最低，仍建议人工确认')
    _kpi(q4, '同键报名价不一', f'{cnt["报名价不一"]}', '疑不同档，需回底表核对')
    _kpi(q5, '承接SKU ID跨商品ID', f'{cnt["SKU ID跨多个商品ID"]}',
         '源表SKU ID填错，已改按承接ID汇聚')

    if not flagged.empty:
        with st.expander(f'📋 查看 {len(flagged)} 行带标注的明细'):
            show = flagged[['period', 'std_name', 'product_id', 'sku_id', 'sku_raw',
                            'signup_price', 'price', 'src_currency', 'signup_src',
                            'final_src', 'krw_rate', 'src_row', 'flag']].copy()
            show['韩币原值'] = show.apply(_krw_src, axis=1)
            show['period'] = show['period'].map(lambda x: PERIOD_LABEL.get(x, x))
            st.dataframe(show.rename(columns={
                'period': '期次', 'std_name': '商品名', 'product_id': '商品ID',
                'sku_id': '承接SKU ID(仅参考)', 'sku_raw': 'SKU选项',
                'signup_price': '报名价($)', 'price': '到手价($)',
                'src_row': '源表行号', 'flag': '标注'})
                .drop(columns=['src_currency', 'signup_src', 'final_src', 'krw_rate']),
                use_container_width=True, hide_index=True)

    st.markdown('<div class="sec">🎯 接下来去哪</div>', unsafe_allow_html=True)
    s1, s2 = st.columns(2)
    s1.markdown("""<div class="scn"><div class="e">🔎</div><div class="t">手上一批SKU要核价</div>
      <div class="d">切到「SKU批量查价」，丢 Excel 进去，出 4 期报名价+到手价</div></div>""",
                unsafe_allow_html=True)
    s2.markdown("""<div class="scn"><div class="e">🔍</div><div class="t">只想看某个品</div>
      <div class="d">切到「商品档案」，输商品名或ID，看它的历史价格轨迹</div></div>""",
                unsafe_allow_html=True)


# ─────────────────────────────────────────────
# 模块三：商品档案（手动输名称查历史价）
# ─────────────────────────────────────────────
def _product_table(p, input_sku='', group_id=None):
    """把一个商品的四期双价摊成一张表（与批量查价同一套取价口径）。
      group_id 给了具体同款簇时，只摊该簇的四期（簇里没有的期=本期未报）。"""
    if group_id is not None:
        picks = SQ._group_period_picks(p['rows'], group_id)
    else:
        picks = SQ._pick_period_price(p['rows'], input_sku, shoe=p['shoe'])
    rows = []
    for p_ in PERIODS:
        v = picks.get(p_)
        if not v:
            rows.append({'期次': PERIOD_LABEL.get(p_, p_), '取价判定': '本期未报',
                         '报名价($)': None, '到手价($)': None, '降幅%': None,
                         'SKU选项': '', '标注': ''})
            continue
        sp, fp = v['signup'], v['price']
        take = v['verdict'] == 'take'
        rows.append({
            '期次': PERIOD_LABEL.get(p_, p_),
            '取价判定': {'take': '取到价', 'ref': '仅参照',
                        'nomatch': '型号不符', 'novalue': '本期无到手价'}.get(v['verdict'], v['verdict']),
            '报名价($)': round(sp, 2) if sp is not None and pd.notna(sp) else None,
            '到手价($)': round(fp, 2) if fp is not None and pd.notna(fp) else None,
            '降幅%': round((sp - fp) / sp * 100, 1) if (take and sp and fp and sp > 0) else None,
            'SKU选项': v['sku_raw'],
            '标注': v['flag'] if take else ('参照价' if v['verdict'] == 'ref' else ''),
        })
    return pd.DataFrame(rows)


def page_product():
    """商品档案：手动输入商品名/ID → 四期报名价+到手价轨迹"""
    try:
        SQ.get_cached_products()
    except Exception as e:  # noqa
        st.error(f'读取底表失败：{e}')
        return

    st.markdown('<div class="sec">🔍 商品档案</div>', unsafe_allow_html=True)
    st.markdown('<div class="explain">输入商品名（品牌词/型号词都行，中韩文都可以）或商品ID，'
                '看这个品过去四期分别报了多少钱、到手多少钱。<b>同款不同期换过商品ID也能连上</b>。</div>',
                unsafe_allow_html=True)

    kw = st.text_input('输入商品名称 或 商品ID', key='prod_kw',
                       placeholder='例如：AULA F108 / 에디파이어 / 1005008489394609')
    if not kw.strip():
        st.info('先输入关键词再查～')
        return

    hits = SQ.search_products(kw)
    if not hits:
        st.warning('底表里没有这个品。可能是：① 名字写法差太多，换个关键词；'
                   '② 这个品过去四期没报过名（新品）。')
        return
    st.caption(f'找到 {len(hits)} 个候选商品')

    labels = [f"{p['std_name'][:60]}　｜　{len(p['ids'])}个ID · {p['rows']['period'].nunique()}期历史"
              for p in hits]
    sel = st.selectbox('选择商品', list(range(len(hits))), format_func=lambda i: labels[i],
                       key='prod_sel')
    p = hits[sel]
    rows = p['rows']

    h1, h2, h3, h4 = st.columns(4)
    _kpi(h1, '历史期数', f"{rows['period'].nunique()} / {len(PERIODS)}",
         '这四期里报过几期')
    _kpi(h2, '历史最低到手价', _fmt_money(pd.to_numeric(rows['price'], errors='coerce').min()),
         '跨期最低，作降价底线参考')
    last_p = max([x for x in PERIODS if x in set(rows['period'])],
                 key=lambda x: PERIODS.index(x), default=None)
    last_price = pd.to_numeric(rows[rows['period'] == last_p]['price'], errors='coerce').min() if last_p else None
    _kpi(h3, '最近一期到手价', _fmt_money(last_price), PERIOD_LABEL.get(last_p, '-') if last_p else '本期未报')
    _kpi(h4, '用过的商品ID', f"{len(p['ids'])}", ' / '.join(sorted(p['ids']))[:60] or '-')

    gid_all = 'ALL'
    gid_sel = None
    gid_opts = [gid_all]
    gid_labels = {gid_all: '（全部SKU · 各期取当期最低价）'}
    if not p['shoe'] and 'sku_group_id' in rows.columns and rows['sku_group_id'].nunique() > 1:
        for gid in sorted({int(x) for x in rows['sku_group_id']}):
            g = rows[rows['sku_group_id'] == gid]
            sig = str(g['opt_canon'].iloc[0]).strip() or '（未解析出规格 · 按原文成簇）'
            gid_opts.append(gid)
            gid_labels[gid] = (f'{sig[:46]}　｜　{g["period"].nunique()}/{len(PERIODS)}期　｜　'
                               f'{len(g)}行　｜　'
                               f'{_fmt_money(pd.to_numeric(g["price"], errors="coerce").min())}')
        st.markdown('<div class="sec-sub" style="margin-top:14px">🧩 选一个 SKU 同款簇看它自己的四期链</div>',
                    unsafe_allow_html=True)
        gid_pick = st.selectbox('SKU 同款簇（同商品下不同规格已分开）', gid_opts,
                                format_func=lambda i: gid_labels[i], key='prod_gid',
                                label_visibility='collapsed')
        gid_sel = None if gid_pick == gid_all else gid_pick

    tbl = _product_table(p, group_id=gid_sel)
    priced = tbl.dropna(subset=['到手价($)'])
    if not priced.empty:
        st.markdown('<div class="sec">💹 报名价 / 到手价走势</div>', unsafe_allow_html=True)
        st.markdown('<div class="explain">上面那条是<b>报名价</b>（活动申报的原价），'
                    '下面那条是<b>到手价</b>（顾客实际付的钱）。两线距离越大，说明补贴叠得越深。</div>',
                    unsafe_allow_html=True)
        ch = tbl.set_index('期次')[['报名价($)', '到手价($)']]
        st.line_chart(ch)
        if len(priced) >= 2:
            first, last = priced['到手价($)'].iloc[0], priced['到手价($)'].iloc[-1]
            chg = (last - first) / first * 100 if first else 0
            if chg > 0.5:
                badge, cls = f'↑ 到手价上涨 {chg:.1f}%', 'b-up'
            elif chg < -0.5:
                badge, cls = f'↓ 到手价下降 {abs(chg):.1f}%', 'b-down'
            else:
                badge, cls = '→ 价格基本持平', 'b-flat'
            st.markdown(f'首期 → 最近一期：<span class="badge {cls}">{badge}</span>　'
                        f'最低 <b>${priced["到手价($)"].min():.2f}</b>　'
                        f'最高 <b>${priced["到手价($)"].max():.2f}</b>', unsafe_allow_html=True)

    st.markdown('<div class="sec">📋 四期价格明细</div>', unsafe_allow_html=True)
    st.dataframe(tbl, use_container_width=True, hide_index=True,
                 column_config={'报名价($)': st.column_config.NumberColumn(format='$%.2f'),
                                '到手价($)': st.column_config.NumberColumn(format='$%.2f')})

    st.markdown('<div class="sec">🧾 底表原始行（同款多行都在这里）</div>', unsafe_allow_html=True)
    raw = rows[['period', 'sku_raw', 'opt_canon', 'signup_price', 'price', 'subsidy_usd',
                'supply_type', 'channel', 'manager', 'src_currency', 'signup_src', 'final_src',
                'krw_rate', 'src_row', 'n_dup', 'flag']].copy()
    raw['韩币原值'] = raw.apply(_krw_src, axis=1)
    raw['period'] = raw['period'].map(lambda x: PERIOD_LABEL.get(x, x))
    raw = raw.rename(columns={
        'period': '期次', 'sku_raw': 'SKU选项', 'opt_canon': 'SKU归一签名',
        'signup_price': '报名价($)', 'price': '到手价($)',
        'subsidy_usd': 'code补贴($)', 'supply_type': '供给类型', 'channel': '渠道/网红',
        'manager': '对接人', 'src_row': '源表行号', 'n_dup': '汇聚行数',
        'flag': '标注'}).drop(
        columns=['src_currency', 'signup_src', 'final_src', 'krw_rate'])
    st.dataframe(raw, use_container_width=True, hide_index=True)
    all_flat = 'opt_canon' in rows.columns and \
        (rows['opt_canon'].astype(str).str.strip() == SG.NO_INFO_LABEL).all()
    if p['shoe']:
        st.caption('👟 这个品按<b>鞋类</b>口径处理：商品名同款即同款，尺码/颜色/货号不影响取价，各期直接取当期最低价。')
    elif all_flat:
        st.caption('🧩 这个品各期都没写有效 SKU 选项（`单一sku`／`단일 옵션`／空白等占位值），'
                   '按口径直接<b>按商品名</b>成一条同款链：各期取当期最低价的成对报名价/到手价。')
    elif gid_sel is not None:
        gsel = rows[rows['sku_group_id'] == gid_sel]
        flat_chain = len(gsel) > 0 and 'opt_canon' in gsel.columns and \
            str(gsel['opt_canon'].iloc[0]).strip() == SG.NO_INFO_LABEL
        st.caption(('🧩 上面的「四期价格明细 / 走势」已锁定 SKU 同款簇 '
                    f'<b>{gid_labels[gid_sel]}</b>：这一簇是跨期归一后判定为同一个 SKU 的行，'
                    '簇里没有的期次＝这个 SKU 当期没报名，不会拿别的规格补价。')
                   if not flat_chain else
                   ('🧩 这个商品的底表行<b>都没写有效 SKU 选项</b>（`单一sku`／空白等占位值），'
                    f'按你的口径直接按<b>商品名</b>成一条同款链：锁定的簇 <b>{gid_labels[gid_sel]}</b>，'
                    '各期取当期最低价的成对报名价/到手价。'))
    else:
        st.caption('💡 上表是该商品在底表里的全部行；选上方某个 <b>SKU 同款簇</b>，'
                   '明细就只看那一档 SKU 自己的四期链（跨期写法不同已归一）。')


def render():
    """历史价格查询页内容（大标题由 app.py / history_app.py 提供）"""
    inject_css()
    tab_q, tab_d, tab_p = st.tabs(['🔎 SKU批量查价', '🏠 总览', '🔍 商品档案'])
    with tab_q:
        page_sku_query()
    with tab_d:
        page_overview()
    with tab_p:
        page_product()
