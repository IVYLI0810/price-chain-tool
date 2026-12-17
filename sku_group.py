"""
SKU 维度同款聚合 · 选项归一 + 跨期成簇
──────────────────────────────────────────────
背景（2026-12 双十一）：底表原来只在「同一期 + SKU选项字面完全相同」时并成一行，
跨期链因此是断的——实测 114 个承接ID 跨 2 期以上却各期选项写法零交集
（3月写 `Summit`、11月写 `颜色=miro|尺码=42`），导致四期齐全的同款只有 17 行。

本模块做三件事：
  1) canon_option()  把一个 SKU选项单元格归一成规范串 + 维度字典
     · 剥掉不参与 SKU 身份的噪音：发货地(China Mainland)、库存备注、行尾货号、占位值(单一SKU/단일옵션)
     · 中/英/韩混写与拼写变体统一：검정색=Black、eu플러그=EU Plug、sliver=Silver
     · 容量/内存/瓦数/数量等数值维度统一成规范记法（12GB+256GB / 10000mAh / 2PCS）
  2) 两级成簇（跨期）
     · sku_group_id  严格同款：商品簇 + 全部 SKU 维度一致（含颜色）→ 一条真链
     · spec_group_id 同规格：商品簇 + 只卡影响单价的维度（容量/数量/瓦数/电压/型号/插头）
       颜色各期写法对不上时回退到这里，链史不断，但会注明「按同规格跨期，颜色写法不同」
     · 鞋类按用户口径只看商品名 → 两者都退化成商品簇
  3) merge_note()  给出人话说明：这几期是靠什么信号并起来的

判定信号优先级（用户 2026-12 定的四个下手点）：
  承接ID(商品ID) 为主键 → 商品名兜底（同名换链接并簇）→ SKU选项定簇
  承接SKU ID 不参与成簇（底表里有错：同一 ID 挂多个商品ID、不同规格共用一个 ID）
"""

import collections
import re
import unicodedata

import sku_matcher as M

# ─────────────────────────────────────────────
# 1. 噪音：不是商品属性，不参与 SKU 身份
# ─────────────────────────────────────────────
# 属性名（`颜色=x` 这类结构化写法）里哪些整条丢掉
NOISE_ATTRS = {
    '发货地', '产地', '仓库', 'ship from', 'shipping', '배송지', '배송', '원산지',
    '주요 배송지', '유형', 'remote control', '원격 제어',   # 是否配遥控，底表当列填但各期口径不一
}
# 值层面直接丢弃（发货地常见值）
NOISE_VALUES = {
    'china mainland', 'mainland', 'mainland china', 'cn', 'china', 'korea', 'kr',
    'china', '中国', '中国内地', '중국', '한국',
}
# 占位值：等于「这条没写 SKU」
PLACEHOLDER_RE = re.compile(
    r'^(?:-|—|/|n/?a|none|null|无|暂无|单一\s*sku(?:选项)?|单一|全部\s*(?:sku|颜色|规格)?'
    r'|단일\s*옵션|단일|전체|选择|可选|default|standard\s*sku|1\s*sku)$', re.I)
# 库存/下架备注（写在选项里的运营批注，不是规格）
STOCK_NOTE_RE = re.compile(r'页面没货|没货|缺货|无货|售罄|sold\s*out|품절|재고\s*없', re.I)
# 行尾纯数字货号/色码：`,96524` `，100` `-200`
TRAIL_CODE_RE = re.compile(r'[,，\-–\s/:：]\d{4,}\s*$')

SEP_SPLIT_RE = re.compile(r'\s*[|/；;，,]\s*|\s+')
ATTR_SPLIT_RE = re.compile(r'^([^=]{1,14}?)\s*=\s*(.+)$')

# 只是颜色修饰词、单独出现时不构成色号（`Light Gray` 要并成 light-gray，
# 但 `Light` 不能算一个颜色，否则和别的期的裸色名乱并）
COLOR_MODS = {'light', 'dark', 'bright', 'pale', 'deep', 'hot', 'cold', 'baby',
              'dusty', 'smoky', 'off', 'true', 'neon', 'pastel', 'metallic'}
# 单独是一种色，放在别种色前面时是修饰词（Rose Gold / Sky Blue → 一个色号，不是两个）
COLOR_PREMODS = COLOR_MODS | {'rose', 'sky', 'mint', 'milk', 'coffee'}


# ─────────────────────────────────────────────
# 2. 同义词表（建在 v4 底表实测词频上）
# ─────────────────────────────────────────────
# 颜色补充：韩文「XX색」后缀、中文变体、底表实际拼错
COLOR_EXT = {
    '검정색': 'black', '검정': 'black', '블랙': 'black', '黑色': 'black', '黑': 'black',
    '하얀색': 'white', '흰색': 'white', '화이트': 'white', '白色': 'white', '白': 'white',
    '아이보리': 'ivory', '아이보리색': 'ivory', '米白': 'ivory',
    '회색': 'gray', '그레이색': 'gray', '灰色': 'gray', '灰': 'gray',
    '파란색': 'blue', '블루색': 'blue', '蓝色': 'blue', '蓝': 'blue', '딥블루': 'dark blue',
    '빨간색': 'red', '레드색': 'red', '红色': 'red', '红': 'red',
    '초록색': 'green', '그린색': 'green', '绿色': 'green', '绿': 'green',
    '노란색': 'yellow', '옐로우색': 'yellow', '黄色': 'yellow', '黄': 'yellow',
    '주황색': 'orange', '오렌지색': 'orange', '橙色': 'orange', '橙': 'orange',
    '분홍색': 'pink', '핑크색': 'pink', '粉色': 'pink', '粉': 'pink',
    '보라색': 'purple', '퍼플색': 'purple', '紫色': 'purple', '紫': 'purple',
    '갈색': 'brown', '브라운색': 'brown', '棕色': 'brown', '咖色': 'brown', '咖啡色': 'brown',
    '은색': 'silver', '실버색': 'silver', '银色': 'silver', '银': 'silver',
    'gold색': 'gold', '金色': 'gold', '金': 'gold',
    '베이지색': 'beige', '卡其色': 'khaki', '남색': 'navy', '透明色': 'clear',
    # 底表实测拼错
    'sliver': 'silver', 'gery': 'gray', 'gary': 'gray', 'balck': 'black', 'withe': 'white',
}

# 插头/电压制式（影响单价 → 算 SKU 身份）
PLUG_RE = re.compile(
    r'(eu|us|uk|kr|korea|au|cn|china|jp)\s*[-\s]?(?:plug|플러그|插头|플러그\s*타입)|'
    r'(欧规|美规|英规|韩规|中规|日规|欧式|美式|英式|韩式)', re.I)
PLUG_MAP = {'欧规': 'eu', '美规': 'us', '英规': 'uk', '韩规': 'kr', '中规': 'cn',
            '日规': 'jp', '欧式': 'eu', '美式': 'us', '英式': 'uk', '韩式': 'kr',
            'korea': 'kr', 'china': 'cn'}

# 版本/档位（标配 vs 顶配 → 影响单价）
VER_RE = re.compile(
    r'(标准版|标配|基础版|高配|顶配|豪华版|旗舰版|青春版|标准|'
    r'standard(?:\s+(?:edition|version|kit|set))?|official\s+standard|basic|lite\s*edition|'
    r'de\s*luxe|deluxe|flagship|pro\s*version|일반형|기본형|표준|프리미엄)', re.I)
VER_MAP = {'标准版': 'standard', '标配': 'standard', '标准': 'standard', 'basic': 'standard',
           'official standard': 'standard', '일반형': 'standard', '기본형': 'standard',
           '표준': 'standard', '基础版': 'standard',
           '高配': 'high', '顶配': 'top', '豪华版': 'deluxe', '旗舰版': 'flagship',
           '青春版': 'lite', '프리미엄': 'premium'}

# 「无/不含」类捆绑描述：决定发货内容物 → 影响单价，必须进 SKU 身份
#   No RAM / No Storage / Without Charger / Only Tablet / Only Hand Grip / 单机 / 裸机
ABSENT_RE = re.compile(
    r'(?:no|without|with\s*out)\s+([a-z가-힣][a-z가-힣\s]{1,18}?)'
    r'(?=\s*,|\s*\||\s+-|\s*$|\s+(?:eu|us|kr|uk)\b)'
    r'|only\s+([a-z가-힣][a-z가-힣\s]{1,18}?)'
    r'|(单机|裸机|仅主机|本체만|본체만|不含[^,|，\s]{1,8}|无内存卡|无卡|无存储|无内存)', re.I)
ABSENT_STOP = {'ram', 'storage', 'charger', 'tf', 'sd', 'card', 's', 'and', 'the'}


def _absent_bits(t):
    out = []
    for m in ABSENT_RE.finditer(t):
        frag = next((g for g in m.groups() if g), '').strip().lower()
        if not frag:
            continue
        if re.search(r'[一-鿿가-힣]', frag):
            out.append(re.sub(r'\s+', '', frag))
            continue
        keep = [w for w in re.split(r'\s+', frag) if w in ABSENT_STOP]
        if keep:
            out.append('_'.join(keep[:2]))
    return out


# 键盘键位数：68Key / 84Key / 100Key —— 直接决定售价，绝不能并簇
KEYS_RE = re.compile(r'\b(\d{2,3})\s*(?:key|keys|键|키)\b')
# 独立裸数字（未粘单位），用于簇内对齐：`실버，20` 的 20 该认成 20inch
BARE_NUM_RE = re.compile(r'(?<![a-z0-9.])(\d{1,3}(?:\.\d)?)(?![a-z0-9])')

QTY_RE = re.compile(r'(\d+)\s*[-\s]?(?:pcs|pc|pack|pieces?|개입|개\b)|(\d+)\s*(?:个装|个|只|件|双|条)|'
                    r'(\d+)\s*[-\s]?(?:set|sets|kit|kits|bundle|세트|번들)|'
                    r'(?:set|sets|kit|kits|bundle|세트|번들)\s*[-\s]?(\d+)', re.I)
# `KR Plug` 这种「地区 + 插头」被空白切开后，地区词会被当发货地丢掉 → 先粘回一个词
PLUG_JOIN_RE = re.compile(
    r'(eu|us|uk|kr|korea|au|cn|china|jp)\s+[-\s]?\s*(plug|플러그|插头|규격)', re.I)
# 「套装/配件」这类无数字的捆绑描述
BUNDLE_RE = re.compile(r'(?:with|不含|含)\s*(?:accessor(?:y|ies)|配件|赠品|tf\s*card|sd\s*card)|'
                       r'only\s+(?:tablet|body|unit)|单机|裸机|仅主机|본체만|no\s+(?:tf|sd)\s*card|'
                       r'无内存卡|无卡', re.I)
# 带名字的套装也决定单价：Baseus 耳机 `Black` $21.49 vs `Earring Set Black` $25.09，差 17%，
# 只留 color=black 会并成一簇、查询时静默取低价。`Set 2`/`Set B` 这种编号变体同理。
# 颜色词（`White set`/`Pink Set`）在这里不算——那个 set 是噪音，颜色由后面统一抽。
SET_BUNDLE_RE = re.compile(r'(?<![a-z0-9])([a-z]{2,})\s+set\b(?![a-z0-9])|'
                           r'(?<![a-z0-9])\bset\s+([a-z0-9]{1,3})\b(?![a-z0-9])', re.I)

# 内存/存储：`12GB 256GB` `12+256G` `8G256G` `12gb256gb`
_RAMROM_RE = re.compile(r'(\d{1,3})\s*(?:\+|g\s*b?\s*)\s*(\d{2,4})\s*(?:g(?:b)?|t(?:b)?)?', re.I)
_CAP_RE = re.compile(r'(\d+(?:\.\d+)?)\s*(gb|tb|mb)\b', re.I)
# 容积：车载冰箱 20L/25L、水壶 1.5L——和容量一样直接决定价钱
_VOL_RE = re.compile(r'(?<![a-z0-9])(\d+(?:\.\d+)?)\s*(l|ml|리터|liter|litre|gal|oz)(?![a-z0-9])', re.I)
_MAH_RE = re.compile(r'(\d+(?:\.\d+)?)\s*(mah|wh)\b', re.I)
_W_RE = re.compile(r'(\d+(?:\.\d+)?)\s*(w|kw)\b', re.I)
_V_RE = re.compile(r'(\d+(?:\.\d+)?)\s*v\b', re.I)
_LEN_RE = re.compile(r'(\d+(?:\.\d+)?)\s*(inch|inches|인치|cm|mm|m|ft|码)\b', re.I)
_SIZE_RE = re.compile(r'(?:尺码|size|eu|us|uk)\s*[=:\s]\s*(\d{2}(?:\.\d)?)|(?<![\d.])(\d{2}(?:\.\d)?)(?=[\s,，|]|$)')

# 修饰词（型号身份）：复用 sku_matcher 的词表，补底表实测
MODS = set(M.MODEL_MODIFIERS) | {'v2', 'v3', 'ii', 'iii', 'elite', 'neo', 'air2', 'gt', 'turbo',
                                  'haptic', 'wireless', 'wired'}


def _half(s):
    return unicodedata.normalize('NFKC', str(s or ''))


def _color_canon(w):
    w = w.strip().lower().strip('.-')
    for mp in (COLOR_EXT, M.COLOR_ALIAS, M.COLOR_MULTILINGUAL):
        if w in mp:
            w = mp[w]
    return w


# ─────────────────────────────────────────────
# 3. 归一主函数
# ─────────────────────────────────────────────
# 这些属性名要留在 text 里帮判语义（尺码=42 vs 45W），但算残值时剥掉
_ATTR_WORDS = ('颜色', '尺码', '发货地', '插头类型', '插头', '容量', '内存', '存储器', '版本',
               '型号', '规格', '套装', '数量', '长度', '功率', '电压', '尺寸', '样式', '款式',
               '색상', '크기', '용량', '메모리', '번들', '플러그', '수량', '길이', '출력', '버전',
               '색', '사이즈', 'color', 'size', 'capacity', 'memory', 'bundle', 'plug', 'version',
               'model', 'qty', 'length', 'output', 'voltage', 'capacity')


def canon_option(raw) -> tuple:
    """SKU选项单元格 → (规范串, 维度dict)。

    规范串只保留「参与 SKU 身份」的信息，跨期同义写法必须落到同一个键。
    两步走：① 带属性名的片段（`尺码=42`、`배터리 용량(mah)=10000`）按属性名直接把值
    路由到对应维度——各期属性名写法不同但含义相同，路由后就能对上；
    ② 没属性名的裸值（`F108 Pro Gray,96753`）走通用文本扫描。
    """
    d = {k: None for k in ('color', 'size', 'qty', 'cap', 'ram', 'rom', 'mah', 'watt', 'volt',
                           'plug', 'len', 'keys', 'mod', 'ver', 'bundle', 'absent', 'model',
                           'vol', 'nums', 'other')}
    s = _half(raw)
    # `KR Plug` / `EU 플러그` 先粘成 `KRPlug`，否则空白切词后地区名会被当发货地扔掉
    s = PLUG_JOIN_RE.sub(lambda m: m.group(1) + m.group(2), s)
    if not s.strip():
        return '', d

    pairs = []                                   # [(属性名, 值)]，属性名可为空
    for part in SEP_SPLIT_RE.split(s.replace('\n', ' | ')):
        part = part.strip(' -—–:：,，')
        if not part:
            continue
        if STOCK_NOTE_RE.search(part):                      # 「Black|页面没货了」整条扔
            continue
        part = TRAIL_CODE_RE.sub('', part).strip().lower()   # 行尾 4+ 位货号/色码
        m = ATTR_SPLIT_RE.match(part)
        attr, val = (m.group(1).strip(), m.group(2).strip()) if m else ('', part)
        if attr and any(a in attr for a in NOISE_ATTRS):
            continue                                        # 发货地/产地/是否遥控 → 不是商品属性
        if PLACEHOLDER_RE.match(val) or val in NOISE_VALUES:
            continue                                        # 단일옵션 / ChinaMainland 这类占位与地区
        pairs.append((attr, val or attr))

    attrs = ' '.join(a for a, _ in pairs)
    text = ' '.join(v for _, v in pairs).strip()
    if not text or PLACEHOLDER_RE.match(text):
        return '', d

    # 双轨：text 保持原样（粘连写法靠它抓 8G256GB / F108Pro 这类整块规格），
    # words 把数字↔字母与已知颜色/修饰词切开（F108ProBlackAndGrey → f108 pro black and grey），
    # 颜色与修饰词只在切分串上判，避免 black 被短别名 bl 误判成 black+blue。
    words = re.sub(r'(?<=[0-9])(?=[a-z가-힣])|(?<=[a-z가-힣])(?=[0-9])', ' ', text)
    for term in _PEEL_TERMS:
        if term in words:
            words = words.replace(term, f' {term} ')
    words = re.sub(r'\s+', ' ', words).strip()

    def eat(sub):
        """从 text 里挖走一段已归一的信息，防止它变成残留噪音。"""
        nonlocal text, words
        sub = str(sub or '').strip()
        if sub:
            text = text.replace(sub, ' ')
            words = words.replace(sub, ' ')

    def vals_of(*keys):
        """取属性名命中 keys 的那些片段的值。"""
        return [v for a, v in pairs if a and any(k in a for k in keys)]

    # ── ① 属性名路由（优先，最准）：各期属性名写法不同但含义相同，路由后才对得上
    got = vals_of('尺码', '사이즈', 'size')
    if got:
        nums = [n for v in got for n in re.findall(r'\d{2}(?:\.\d)?(?![\da-z])', v)]
        if nums:
            d['size'] = nums[0]
    sized = vals_of('수하물크기', '크기', '길이', '长度', '尺寸', 'inch', '인치')
    if sized:
        for a, b in re.findall(r'(\d+(?:\.\d+)?)\s*(inch|인치|cm|mm|in)\b', ' '.join(sized)):
            d['len'] = f'{float(a):g}{"inch" if b in ("in", "인치") else b}'
            break
    if not d['len']:
        for a, b in re.findall(r'(\d+(?:\.\d+)?)\s*(inch|인치|吋|寸)\b', text):
            d['len'] = f'{float(a):g}inch'
            break

    # ── ② 通用数值维度：12GB 256GB / 12+256G / 8G256G → ram+rom 或 cap
    m = _RAMROM_RE.search(text)
    if m:
        d['ram'], d['rom'] = f'{int(m.group(1))}g', f'{int(m.group(2))}g'
        eat(m.group(0))
    caps = list(dict.fromkeys(f'{float(a):g}{b}' for a, b in _CAP_RE.findall(text)))
    if caps:
        if not (d['ram'] or d['rom']):
            d['cap'] = '+'.join(caps)
        for a, b in _CAP_RE.findall(text):
            eat(f'{a}{b}')
            eat(f'{a} {b}')
    vols = list(dict.fromkeys(f'{float(a):g}{b.lower()}'
                              for a, b in _VOL_RE.findall(text)))
    if vols:
        d['vol'] = '+'.join(vols)
        for a, b in _VOL_RE.findall(text):
            eat(f'{a}{b}')
            eat(f'{a} {b}')
    for key, rx in (('mah', _MAH_RE), ('watt', _W_RE), ('volt', _V_RE)):
        m = rx.search(text)
        if m:
            d[key] = m.group(0).replace(' ', '')
            eat(m.group(0))
    m = _LEN_RE.search(text)
    if m and not d['len']:
        unit = {'인치': 'inch', 'inches': 'inch', 'in': 'inch', '码': 'm'}.get(m.group(2), m.group(2))
        d['len'] = f'{float(m.group(1)):g}{unit}'
        eat(m.group(0))
    m = QTY_RE.search(text)
    if m:
        d['qty'] = next((g for g in m.groups() if g), None)
        eat(m.group(0))
    mk = KEYS_RE.search(text) or re.search(r'(?<=[a-z])(\d{2,3})(?=key\b)', text)
    if mk:
        d['keys'] = mk.group(1) + 'key'
        eat(mk.group(0))
    ab = _absent_bits(text)
    if ab:
        d['absent'] = '+'.join(sorted(set(ab))[:3])
    mb = BUNDLE_RE.search(text)
    if mb:
        d['bundle'] = re.sub(r'\s+', ' ', mb.group(0))
        eat(mb.group(0))
    if not d['bundle']:
        ms = SET_BUNDLE_RE.search(text)
        if ms:
            w = (ms.group(1) or ms.group(2) or '').lower()
            # 颜色词和属性名不算套装（`White set` 的 set 是噪音，`12-Color Set` 的 color 是属性名）
            if w and w not in _COLOR_TERMS and w not in _ATTR_WORDS:
                d['bundle'] = f'{w} set'
                eat(ms.group(0))
    mp = PLUG_RE.search(text)
    if mp:
        g = next((x for x in mp.groups() if x), '')
        d['plug'] = PLUG_MAP.get(g.lower(), g.lower())
        eat(mp.group(0))
    elif vals_of('플러그', '插头', 'plug', '规'):
        m = re.search(r'\b(eu|us|uk|kr|au|cn|jp)\b', text)
        if m:
            d['plug'] = m.group(1)
            eat(m.group(0))
    mv = VER_RE.search(text)
    if mv:
        d['ver'] = VER_MAP.get(re.sub(r'\s+', ' ', mv.group(0)), re.sub(r'\s+', ' ', mv.group(0)))
        eat(mv.group(0))

    # ── 颜色：跨中/英/韩，复合词内嵌也算（F108ProBlackAndGrey → black+gray）
    wt = re.split(r'\s+', words)
    cols, eaten = set(), []
    i = 0
    while i < len(wt):
        t, nxt = wt[i], (wt[i + 1] if i + 1 < len(wt) else None)
        two = f'{t} {nxt}' if nxt else ''
        if two in _COLOR_MAP:                       # 表里已有的复合色（smoky pink）
            cols.add(_color_canon(two).replace(' ', '-'))
            eaten += [t, nxt]
            i += 2
            continue
        if t in COLOR_PREMODS and nxt in _COLOR_TERMS:  # Light Gray / Rose Gold → 一个色号
            cols.add(f'{t}-{_color_canon(nxt)}'.replace(' ', '-'))
            eaten += [t, nxt]
            i += 2
            continue
        if t in _COLOR_TERMS:
            c = _color_canon(t).replace(' ', '-')
            if c not in COLOR_MODS:                  # 单独的 Light/Dark 是修饰词，不是色
                cols.add(c)
                eaten.append(t)
        i += 1
    if cols:
        d['color'] = '+'.join(sorted(cols))
        for term in sorted(set(eaten), key=len, reverse=True):
            text = re.sub(r'(?<![a-z])' + re.escape(term) + r'(?![a-z])', ' ', text)
            words = re.sub(r'(?<![a-z])' + re.escape(term) + r'(?![a-z])', ' ', words)

    # ── 型号修饰词（Pro/Plus… 改变型号身份 → 硬门槛）
    mods = sorted(t for t in wt if t in MODS)
    if mods:
        d['mod'] = '+'.join(mods)
    for w in mods:
        text = re.sub(r'(?<![a-z])' + re.escape(w) + r'(?![a-z])', ' ', text)
        words = re.sub(r'(?<![a-z])' + re.escape(w) + r'(?![a-z])', ' ', words)

    # ── 尺码兜底
    if not d['size']:
        m2 = re.search(r'(?:尺码|사이즈|size)\s*[=:]?\s*(\d{2}(?:\.\d)?)(?![\da-z])', attrs + ' ' + text)
        if m2:
            d['size'] = m2.group(1)
            eat(m2.group(0))

    # ── 型号码：字母+数字（t921 / f108 / wx242 / qi2.2）。纯数字、单位、已归一的数值不算
    units = ('gb', 'tb', 'mb', 'wh', 'mah', 'kw', 'pcs', 'pc', 'inch', 'cm', 'mm',
             'm', 'g', 'kg', 'l', 'ml', 'hz', 'pin', 'core')
    codes = []
    for c in re.findall(r'\b[a-z]{1,6}[-]?\d{1,5}(?:\.\d+)?[a-z]*\b', text):
        m3 = re.fullmatch(r'([a-z]{1,6})(\d+(?:\.\d+)?)([a-z]*)', c)
        if not m3:
            continue
        pre, num, suf = m3.groups()
        if pre in units or suf in units:                 # 256gb / 10000mah 属数值维度
            continue
        if not pre:
            continue
        codes.append(c)
    if codes:
        d['model'] = '+'.join(sorted(set(codes))[:4])
    for c in sorted(set(codes), key=len, reverse=True):
        text = re.sub(re.escape(c), ' ', text)
        words = re.sub(r'(?<![a-z가-힣])' + re.escape(c) + r'(?![a-z가-힣])', ' ', words)

    # ── 剩余裸数字：没被任何维度吃掉的整数（钓鱼线编数 8/12、档位、件数…）
    #    数字不同＝不同货，进严格签名；但不进「同规格」层，避免把 D 类回退链全打断
    used = set()
    for k, v in d.items():
        if v and k not in ('other', 'nums'):
            used.add(str(v))
            used.add(re.sub(r'\D', '', str(v)))
    left = [t for t in re.split(r'\s+', words)
            if re.fullmatch(r'\d{1,4}(?:\.\d+)?', t)
            and t not in used and re.sub(r'\D', '', t) not in used]
    if left:
        d['nums'] = '+'.join(sorted(set(left), key=lambda x: (len(x), x)))

    # ── 剩余文本（纯描述，跨期写法差异最大）：不进严格签名，只作参照与候选判定
    junk = set(NOISE_VALUES) | {'china', 'mainland', 'the', 'and', 'for', 'with', 'no', 'of',
                                '타입', '규격', '类型', 'plug', '플러그', 'korea', 'kr', 'eu', 'inch', '인치',
                                'us', 'uk', 'new', 'model', 'set', 'kit', 'size', 'capacity',
                                'chinamainland', 'mainlandchina', 'option', '옵션'}
    # 已被某个维度吃掉的信息（8G256GB→ram/rom、84Key→keys）不再算残留
    vals = ' ' + ' '.join(str(v) for k, v in d.items() if v and k != 'other') + ' '
    junk |= set(units) | {'key', 'keys', '键', '키', 'set', 'pcs', 'without', 'only'}
    resid = [t for t in re.split(r'\s+', words)
             if t and len(t) > 1 and t not in junk and t not in _ATTR_WORDS and t not in vals
             and not any(t in a for a in attrs.split())
             and not re.fullmatch(r'[\d\.\-+=/|,，:：~×*()"\']+', t)]
    d['other'] = ' '.join(sorted(dict.fromkeys(resid))) or None

    bits = [f'{k}={d[k]}' for k in ('model', 'mod', 'ver', 'keys', 'qty', 'cap', 'vol',
                                    'ram', 'rom', 'mah', 'watt', 'volt', 'len', 'plug',
                                    'size', 'color', 'nums',
                                    'bundle', 'absent') if d[k]]
    return '|'.join(bits), d


# 颜色整表（中/韩/英 + 底表实际拼错），键=原词、值=规范色
_COLOR_MAP = {}
for _pool in (M.COLOR_MULTILINGUAL, M.COLOR_ALIAS, COLOR_EXT,
              {w: w for w in M.COLOR_WORDS}):
    for _t in _pool:
        _k = str(_t).lower()
        if len(_k) >= 2:
            _COLOR_MAP[_k] = _color_canon(_k)
# 只有整词才判色（短别名 bl/bk 不参与子串，否则 black 会被判成 black+blue）
_COLOR_TERMS = set(_COLOR_MAP)
# 复合词切分只放行长度≥4 的拉丁词与全部中/韩词
_PEEL_TERMS = sorted([t for t in _COLOR_MAP
                      if re.search(r'[一-鿿가-힣]', t) or len(t) >= 4]
                     + [w for w in MODS if len(w) >= 4], key=len, reverse=True)


# ─────────────────────────────────────────────
# 4. 跨期成簇
# ─────────────────────────────────────────────
# 影响单价的维度（数量/容量/内存/瓦数/电压/长度/插头/型号/版本/捆绑）
SPEC_KEYS = ('model', 'mod', 'ver', 'keys', 'qty', 'cap', 'vol', 'ram', 'rom', 'mah', 'watt',
             'volt', 'len', 'plug', 'bundle', 'absent')
# 颜色/尺码参与「严格同款」，但各期写法差异大 → 对不上时回退到 SPEC 级并标注


def sig_spec(dims) -> str:
    return '|'.join(f'{k}={dims[k]}' for k in SPEC_KEYS if dims.get(k))


def sig_strict(dims, raw_text='') -> str:
    parts = [sig_spec(dims)]
    for k in ('color', 'size', 'nums'):
        if dims.get(k):
            parts.append(f'{k}={dims[k]}')
    sig = '|'.join(x for x in parts if x)
    # 只认出裸数字（`1 Batttery Set`）→ 数字不足以区分货物，仍退回原文归一
    if sig and not all(x.startswith('nums=') for x in sig.split('|')):
        return sig
    # 一个维度都没抽出来（底表就写了个颜色名或裸文本）→ 退回原文归一，
    # 否则同商品下所有"没规格"的行会被并成一个假簇
    return 'raw=' + M.norm_text(raw_text).replace(' ', '')


def product_clusters(detail) -> dict:
    """承接ID → 商品簇根（同名挂多个ID=换链接，并查集并起来）。与 sku_query.build_products 同口径。"""
    pids = [p for p in detail['product_id'].unique() if str(p).strip()]
    parent = {p: p for p in pids}

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    # 与 sku_query.build_products 同口径：名称键只取首行再归一，别让空格/标点/大小写
    # 或名字下面跟的运营批注（`8月到手价:59.41`）把同一个商品的两个承接ID 拆成两簇
    named = detail[detail['product_id'].isin(pids)].assign(
        _nk=detail['std_name'].map(M.name_key))
    for ids in named.groupby('_nk')['product_id'].unique():
        ids = [i for i in ids if str(i).strip()]
        for other in ids[1:]:
            a, b = find(ids[0]), find(other)
            if a != b:
                parent[b] = a
    return {p: find(p) for p in pids}


def align_dims(rows_dims):
    """簇内数值对齐：这一行只写了裸数字（`실버，20`），而同簇别的行写了 `20 INCH Silver`
    → 用簇内已有的单位把这个数字解释成同一个维度。只在「该维度本行没值」且
    「簇内该数字唯一命中一个取值」时才补，避免瞎猜。

    rows_dims: [(dims, raw)] → 返回补过维度的 dims 列表（不改原 dict 之外的结构）
    """
    vocab = collections.defaultdict(lambda: collections.defaultdict(set))  # dim -> 数字 -> {完整值}
    for dims, _ in rows_dims:
        for k in ('len', 'qty', 'size', 'cap', 'vol', 'mah', 'watt', 'volt', 'keys'):
            v = dims.get(k)
            if not v:
                continue
            for n in re.findall(r'\d+(?:\.\d+)?', str(v)):
                vocab[k][n].add(v)
    out = []
    for dims, raw in rows_dims:
        d = dict(dims)
        bare = [n for n in BARE_NUM_RE.findall(M.norm_text(raw))]
        for k, num_by_val in vocab.items():
            if d.get(k) or not bare:
                continue
            hits = {v for n in bare if n in num_by_val for v in num_by_val[n]}
            if len(hits) == 1:
                d[k] = hits.pop()
        out.append(d)
    return out


NO_INFO_LABEL = '（无SKU选项·按商品名成链）'
# 到手价空着时按报名价兜底，flag 里写这个标记。兜底价不是页面上真出现过的到手价，
# 取价和比价都要让它排在真价后面，否则会给出底表里不存在的价。
FALLBACK_MARK = '到手价按报名价兜底'


def is_no_info(dims) -> bool:
    """这一行等于没写 SKU：空白、`单一sku`/`단일옵션`/`/`/`-`、只有发货地或库存备注。
      剥完噪音后既没有任何维度、也没有残留文本 → 拿它分 SKU 只会把一条链白白拆断。"""
    return not _sig_of(dims) and not (dims.get('other') or '').strip()


def group_rows(detail):
    """给底表每行打 opt_canon / opt_extra / sku_group_id / spec_group_id。原地加列，返回统计。

      sku_group_id  严格同款：商品簇 + 影响单价的维度 + 颜色/尺码 一致 → 四期能连成真链
      spec_group_id 同规格：商品簇 + 只卡影响单价的维度（颜色各期写法对不上时回退到这级）
      鞋类：尺码/颜色/货号不参与判定（用户口径）→ 两级都退化成商品簇
      无SKU选项/占位值：同样退化成商品簇（用户口径：按商品名匹配，各期取当期最低价）
    两遍走：① 逐行归一 ② 按商品簇做数值对齐后再算签名（`실버，20` 靠同簇的 `20 INCH` 补齐）。
    """
    clusters = product_clusters(detail)
    shoes = {}
    for pid, g in detail.groupby('product_id'):
        pid = str(pid).strip()
        if not pid:
            continue
        shoes[pid] = M.is_shoe(' '.join(g['std_name'].unique()),
                               [o for o in g['sku_raw'] if str(o or '').strip()])

    roots, raws, base_dims = [], [], []
    for _, r in detail.iterrows():
        pid = str(r['product_id']).strip()
        roots.append(clusters.get(pid) or pid or ('name:' + str(r['std_name'])))
        raws.append(str(r['sku_raw']))
        base_dims.append(canon_option(r['sku_raw'])[1])

    # ② 簇内对齐
    per_root = collections.defaultdict(list)
    for i, root in enumerate(roots):
        per_root[root].append(i)
    dims_all = list(base_dims)
    aligned = 0
    for root, idxs in per_root.items():
        fixed = align_dims([(base_dims[i], raws[i]) for i in idxs])
        for i, d in zip(idxs, fixed):
            if d != base_dims[i]:
                aligned += 1
            dims_all[i] = d

    # 「没写 SKU」的行不参与 SKU 分簇：同商品内并成一个簇，跨期直接按商品名连
    noinfo = [is_no_info(d) for d in dims_all]
    flat_root = {root for root, idxs in per_root.items() if all(noinfo[i] for i in idxs)}

    extras, strict_keys, spec_keys = [], [], []
    flat_cnt = 0
    for i, dims in enumerate(dims_all):
        extras.append(dims.get('other') or '')
        pid = str(detail['product_id'].iloc[i]).strip()
        if shoes.get(pid, False):
            strict = spec = 'shoe'                        # 鞋类整期一个簇，跨期也按商品连
        elif noinfo[i] or roots[i] in flat_root:
            strict = spec = 'flat'                        # 无SKU选项 → 按商品名成链
            flat_cnt += 1
        else:
            strict = sig_strict(dims, raws[i])
            spec = sig_spec(dims)
        strict_keys.append(f'{roots[i]}#{strict}' if strict else f'{roots[i]}#NA')
        spec_keys.append(f'{roots[i]}#{spec}' if spec else f'{roots[i]}#NA')

    def _label(k, d, r):
        """簇标签 = 严格签名的可读版；走原文兜底的簇直接标原文，别显示只有 nums 的半截签名。"""
        suf = k.split('#', 1)[1]
        if suf == 'flat':
            return NO_INFO_LABEL
        if suf.startswith('raw='):
            return f'原文·{str(r).strip()[:40]}'
        return _sig_of(d) or f'原文·{str(r).strip()[:40]}'

    detail['opt_canon'] = [_label(k, d, r) for k, d, r in zip(strict_keys, dims_all, raws)]
    detail['opt_extra'] = extras

    def num(keys):
        seen, out = {}, []
        for k in keys:
            if k not in seen:
                seen[k] = len(seen) + 1
            out.append(seen[k])
        return out

    detail['sku_group_id'] = num(strict_keys)
    detail['spec_group_id'] = num(spec_keys)

    return {
        'rows': len(detail),
        '选项可解析': sum(1 for d in dims_all if _sig_of(d)),
        '仅原文可辨的行': sum(1 for k, d in zip(strict_keys, dims_all)
                        if not _sig_of(d) and not k.endswith(('#flat', '#shoe'))),
        '簇内对齐补上的行': aligned,
        '按商品名成链的行': flat_cnt,      # 鞋类在上一个分支已截走，这里只剩非鞋类的无信息行
        '按商品名成链的商品簇': len({roots[i] for i, k in enumerate(strict_keys)
                               if k.endswith('#flat')}),
        '严格同款簇': len(set(strict_keys)),
        '同规格簇': len(set(spec_keys)),
        '商品簇': len(set(clusters.values()) | {roots[i] for i, k in enumerate(strict_keys)
                                             if k.startswith('name:')}),
    }


def _sig_of(dims):
    """规范串 = 全部已识别维度有序拼接（跨期同义写法必然落到同一串）。"""
    return '|'.join(f'{k}={dims[k]}' for k in
                    ('model', 'mod', 'ver', 'keys', 'qty', 'cap', 'vol', 'ram', 'rom',
                     'mah', 'watt',
                     'volt', 'len', 'plug', 'size', 'color', 'nums', 'bundle', 'absent')
                    if dims.get(k))


def merge_note(sig_a, sig_b) -> str:
    """两条签名差异 → 人话（并簇依据）。"""
    def parse(s):
        return dict(x.split('=', 1) for x in str(s or '').split('|') if '=' in x)
    ka, kb = parse(sig_a), parse(sig_b)
    diff = [k for k in set(ka) | set(kb) if ka.get(k) != kb.get(k)]
    if not diff:
        return '规格签名完全一致'
    lab = {'color': '颜色写法', 'size': '尺码', 'raw': '原文'}
    return '、'.join(lab.get(k, M.DIM_LABEL.get(k, k)) for k in sorted(diff))
