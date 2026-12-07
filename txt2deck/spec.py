# -*- coding: utf-8 -*-
"""spec.py —— 读 job spec、展开占位符、物化列、生成完整「计划」

工具的中心。`build_plan()` 之后，下游（worksheet/plotting/deck）只消费结果，
不再碰原始 spec —— 所以 `check` 打印的就是将要被构建的东西，一字不差。

占位符作用域（扁平字典，缺 key 立刻报错，不静默留花括号）：
  全局    job / outdir / date / date_dots / sample_label
  dataset ds.id ds.label ds.stem ds.temp ds.n ds.half ds.file  +  同名平铺(label/stem/half/...)
  工作簿  ch（instances 里的变量）
  出图    variant、for_each 里的变量
  幻灯片  repeat / for_each 里的变量
"""
import copy
import datetime
import fnmatch
import itertools
import os
import re
import types
from . import compute, charts, dataio

# dataset 上可以通过 {ds.xxx} 访问的字段
_DS_FIELDS = ('id', 'label', 'stem', 'temp', 'graph_name', 'n', 'half', 'file', 'path', 'sweep_kind',
              't_first', 't_last', 'trend', 'source_label')


def ds_ns(ds):
    """`{ds.label}` 走的是属性访问，所以 ds 必须是个带属性的对象，不能是 dict"""
    fields = {k: ds.get(k) for k in _DS_FIELDS}
    if not fields.get('graph_name'):
        label = str(ds.get('label') or '').strip()
        m = re.fullmatch(r'(\d+(?:\.\d+)?)\s*K(?:\s*(-\d+))?', label, re.I)
        fields['graph_name'] = (f'{float(m.group(1)):g} K{m.group(2) or ""}'
                                if m else label)
    fields['conditions'] = types.SimpleNamespace(**(ds.get('conditions') or {}))
    return types.SimpleNamespace(**fields)


# ------------------------------------------------------------------ 载入

def load(path):
    """按扩展名分派：.yaml/.yml 走 PyYAML；.toml 走标准库 tomllib"""
    ext = os.path.splitext(path)[1].lower()
    if ext in ('.yaml', '.yml'):
        import yaml
        from .templates import _fix_bool_keys
        with open(path, encoding='utf-8') as f:
            # YAML 1.1 会把裸写的 `on:` 读成布尔真 —— 见 templates._fix_bool_keys
            return _fix_bool_keys(yaml.safe_load(f))
    if ext == '.toml':
        import tomllib
        with open(path, 'rb') as f:
            return tomllib.load(f)
    raise ValueError(f'不认识的 spec 扩展名 {ext!r}（用 .yaml / .yml / .toml）')


# ------------------------------------------------------------------ 占位符

class Ctx(dict):
    """缺 key 时**立刻报错** —— 拼错的占位符必须在加载时炸，而不是产出个带花括号的文件名"""

    def __missing__(self, key):
        near = [k for k in self if k.split('.')[-1] == key.split('.')[-1]]
        hint = f'（是不是想写 {near[0]!r}？）' if near else ''
        raise KeyError(f'spec 里的占位符 {{{key}}} 没有定义{hint}')


def expand(text, ctx):
    if not isinstance(text, str):
        return text
    try:
        return text.format_map(ctx)
    except (KeyError, IndexError, ValueError):
        raise
    except Exception as e:
        raise ValueError(f'展开 {text!r} 失败: {e}') from e


def _ctx(base, **extra):
    c = Ctx(base)
    c.update(extra)
    return c


def _ds_ctx(global_ctx, ds, extra=None):
    """dataset 的占位符：既能写 {ds.label}，也能写 {label}"""
    c = _ctx(global_ctx)
    c['ds'] = ds_ns(ds)
    for k in _DS_FIELDS:
        c[k] = ds.get(k)
    if extra:
        c.update(extra)
    return c


# ------------------------------------------------------------------ 列字母

def col_letter(i):
    """0 -> A, 25 -> Z, 26 -> AA"""
    s, i = '', i + 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


# ------------------------------------------------------------------ 工作簿

def _iter_instances(wb):
    inst = wb.get('instances')
    if not inst:
        return [{}]
    return inst


def materialize_workbook(wb, datasets, global_ctx):
    """把 spec 里的一个 workbook 条目物化成若干张「表」的计划。

    返回 [{book, sheet, columns:[{name, letter, labtalk, long, unit, comment,
                                  values, values_notebook}]}]
    """
    out = []
    for inst in _iter_instances(wb):
        inst_ctx = dict(global_ctx)
        inst_ctx.update(inst)
        book_name = expand(wb.get('name', wb.get('id', 'book')), _ctx(inst_ctx))

        for ds in datasets:
            ctx = _ds_ctx(global_ctx, ds, extra=inst)
            sheet_name = expand(wb.get('sheet_name', '{stem}'), ctx)

            cols_out = _materialize_columns(wb.get('columns') or [], ds, ctx,
                                            where=f'workbook {wb.get("id")!r}')

            out.append(dict(book=book_name, sheet=sheet_name, dataset=ds, columns=cols_out))
    return out


def _materialize_columns(cspecs, ds, ctx, where='', offset=0, env=None):
    """把一串列声明物化成 [{name, letter, labtalk, long, unit, comment, values}]。

    列序 = 声明顺序；`letter` 就是由此定出来的，所以列序一变字母就变 ——
    这也是模板配方里 labtalk 必须写**列名**、由 templates.to_labtalk 换算字母的原因。
    `offset` 是这一批列前面已经有多少列（合并成一本时用：第二个数据集的列接着往后排）；
    `env` 传进来就接着用（合并时前后两批列要能互相引用，比如 dR 引用前面那两列）。

    平铺 spec 和 structure 树两条路共用这一个函数，保证行为一致。
    """
    cols_out = []
    for cspec in cspecs:
        src = cspec.get('source') or {}
        if src.get('from_input') == 'all':
            # 原样搬入 input 的每一列
            for h, vals in zip(ds['header'], _raw_cols(ds)):
                cols_out.append(dict(name=h, letter=col_letter(offset + len(cols_out)),
                                     labtalk=None, long=h, unit=None, comment=None,
                                     values=vals, raw=True))
            env = compute.build_env(ds['roles'], ds['half'],
                                    {c['name']: c['values'] for c in cols_out})
            continue

        values = None
        if 'role' in src:
            role = expand(src['role'], ctx)
            if role not in ds['roles']:
                raise KeyError(f'{where} 引用了不存在的 role {role!r}；'
                               f'可用: {sorted(ds["roles"])}')
            values = list(ds['roles'][role])
        elif 'py' in cspec:
            if env is None:
                env = compute.build_env(ds['roles'], ds['half'], {})
            values = compute.eval_col(expand(cspec['py'], ctx), env)
        else:
            raise ValueError(f'{where} 的列 {cspec.get("name")!r} '
                             f'既没有 source 也没有 py')

        # 名字/长名/单位/注释都过一遍展开 —— 合并成一本时靠 `{n}` 区分是第几个数据集
        # （不写占位符时 expand 原样返回，老 spec 不受影响）
        name = expand(cspec['name'], ctx) if cspec.get('name') else f'col{len(cols_out)}'
        cols_out.append(dict(
            name=name,
            letter=col_letter(offset + len(cols_out)),
            labtalk=expand(cspec['labtalk'], ctx) if cspec.get('labtalk') else None,
            long=expand(cspec['long'], ctx) if cspec.get('long') is not None else name,
            unit=expand(cspec['unit'], ctx) if cspec.get('unit') is not None else None,
            comment=(expand(cspec['comment'], ctx) if cspec.get('comment') is not None
                     else None),
            values=values,
            origin_operation=(dict(cspec['origin_operation']) if cspec.get('origin_operation') else None),
            validation_halfwidth=int(cspec.get('validation_halfwidth',0)),
            raw=False,
        ))
        if env is None:
            env = compute.build_env(ds['roles'], ds['half'], {})
        env[name] = values

    return cols_out


def _raw_cols(ds):
    """原始表按表头顺序的列（供 source.from_input: all 用）"""
    key = '_raw_cols'
    if key not in ds:
        header, cols = dataio.read_table(ds['path'], ds.get('_fmt') or {'sep': '\t',
                                                                        'header_rows': 1})
        ds[key] = cols
    return ds[key]


def attach_fmt(ds, fmt):
    ds['_fmt'] = fmt


# ------------------------------------------------------------------ 结构树

_WIN_BAD = set('\\/:*?"<>|')


def file_safe(s):
    """把用户填的字符串变成能当文件名/文件夹名的样子。

    ⚠ **只用于拼文件名，不动 Origin 里的名字**（Origin 的名字宽松得多）。
    每次替换都被 build_plan 记进 plan['renames']，由 check 打出来 —— 不静默。
    """
    out = ''.join(('_' if ch in _WIN_BAD else ch) for ch in str(s))
    out = out.rstrip(' .')                       # Windows 不喜欢结尾的空格和点
    return out or '_'


def _merge_ctx(base, inst):
    """把一层 instances 的一个组合并进上下文（子层能看见父层的键）。

    instance 的值**自己也过一遍展开** —— 这样子层能写 `v: "{ch1_v}"` 去引用父层的值。
    逐个 key 展开（而不是整块），所以同一个 instance 里后面的键能用上前面的键。
    """
    c = dict(base)
    for k, v in (inst or {}).items():
        if isinstance(v, str) and '{' in v:
            v = expand(v, _ctx(c))
        c[k] = v
    return c


def _select_datasets(datasets, sel, tname, where):
    """挑出这一个 (节点, 模板) 要用的数据集。

    sel 是实例上的 `data:` 字典 `{模板名: [选择器]}`；**不写 data: 就是全部数据集**
    （老 spec 一字不变）。选择器按 `id` / `label` / `stem` 精确匹配；
    带通配符（`*?[`）时走 fnmatch，那时允许多个命中（一个模式挑一批）。
    """
    if not sel:
        return list(datasets)
    if not isinstance(sel, dict):
        raise ValueError(f'{where} 的 data: 要写成 dict{{模板名: [选择器]}}，收到 {sel!r}')
    if tname not in sel:
        raise ValueError(
            f'{where} 的 data: 里没有模板 {tname!r} 的选择器（写了的：{sorted(sel)}）。\n'
            f'  数据集是全局一份、标签会重（比如三个组各有一个 `RT 10K-120K`），'
            f'所以这里**不能**悄悄退回「取全部」—— 那会把别的组的也拉进来。\n'
            f'  这个模板不想要数据就别在节点上勾它。')
    items = sel[tname]
    if items is None:
        items = []
    if not items:
        # 明写空表（`IV@T: []`）= **这个组就是没有这个模板的数据**，故意跳过 ——
        # 跟「写了几项但一项都没选中」（那是拼错了，要报错）不是一回事
        return []
    items = list(items)

    def keys(ds):
        return (str(ds.get('id', '')), str(ds.get('label', '')), str(ds.get('stem', '')))

    picked, seen = [], set()
    for it in items:
        s = str(it)
        wild = any(ch in s for ch in '*?[')
        hits = [ds for ds in datasets
                if (any(fnmatch.fnmatch(k, s) for k in keys(ds)) if wild
                    else s in keys(ds))]
        if not hits:
            raise ValueError(
                f'{where} / 模板 {tname!r} 的选择器 {s!r} 没选中任何数据集；'
                f'可用的 id/label: {[(d.get("id"), d.get("label")) for d in datasets]}')
        if len(hits) > 1 and not wild:
            raise ValueError(
                f'{where} / 模板 {tname!r} 的选择器 {s!r} 同时选中了 {len(hits)} 个数据集'
                f'（{[(d.get("id"), d.get("label")) for d in hits]}）——\n'
                f'  标签在不同组之间会重，改用 id，或者写通配符明确表示「就是要一批」。')
        for ds in hits:
            if id(ds) not in seen:
                seen.add(id(ds))
                picked.append(ds)
    return picked


def _check_fits(sel_ds, tname, reg, lctx, where):
    """选中的数据**真能喂给这个模板**吗 —— 对不上就当场点名（别等出图时才炸）。

    两条（2026-10-12 加，因为一个 run 里开始同时有 8 列 IV 和 11 列 RT 了）：
      · 模板 `reads:` 里的 role 这份数据得有（8 列的 IV 没有 ch1_R，喂不了 RT）
      · 模板用了 `{half}` 就要求数据是**折返扫描**（11 列的 RT 是温度扫，
        喂给 IV 配方会画出跟 IV 毫不相干的曲线 —— 以后谁手滑勾错了这里会拦住）
    """
    from . import datascan
    from . import templates as tmod
    need = {expand(role, _ctx(lctx)) for role in tmod.resolved(tname, reg).get('reads', [])}
    mirror = datascan.needs_mirror(reg, tname)
    for ds in sel_ds:
        miss = sorted(need - set(ds.get('roles') or {}))
        if miss:
            raise ValueError(
                f'{where} / 模板 {tname!r} 要的列 {miss} 在这份数据里没有：\n'
                f'  {os.path.basename(ds["file"])}'
                f'（档案 {ds.get("profile") or "全局 input"}，'
                f'有 {sorted(ds.get("roles") or {})}）\n'
                f'  多半是数据挑错了：RT 图要**11 列 RT 文件**（带 ch1/ch2 Resistance 的那套），'
                f'IV 图要 8 列的。')
        if mirror and ds.get('sweep_kind') != 'mirror':
            raise ValueError(
                f'{where} / 模板 {tname!r} 用了 {{half}}（要折返扫描），但这份数据是 '
                f'sweep={ds.get("sweep_kind")!r}：\n  {os.path.basename(ds["file"])}'
                f'（档案 {ds.get("profile") or "全局 input"}）\n'
                f'  RT 这类温度扫的数据不能拿来画 IV。')


def _median_filter(values, k=9):
    """滑动中值（k 为奇数）。用来压掉 R 列在转变区的单点尖峰。"""
    n = len(values)
    if n < 3:
        return list(values)
    k = min(k, n if n % 2 else n - 1)
    if k < 3:
        return list(values)
    half = k // 2
    out = []
    for i in range(n):
        lo, hi = max(0, i - half), min(n, i + half + 1)
        win = sorted(values[lo:hi])
        out.append(win[len(win) // 2])
    return out


def _bin_by_temp(pts, width=None):
    """按温度分箱、箱内取中值（T 和 R 各取中值），返回新的 [(T, R)]。"""
    pts = sorted((t, r) for t, r in pts)
    if not pts:
        return []
    if width is None:
        span = pts[-1][0] - pts[0][0]
        width = min(1.0, max(0.2, span / 600.0))
    out, bucket, key = [], [], None
    for t, r in pts:
        k = int(t // width)
        if key is None or k == key:
            bucket.append((t, r))
            key = k
            continue
        out.append(_median_point(bucket))
        bucket, key = [(t, r)], k
    if bucket:
        out.append(_median_point(bucket))
    return out


def _median_point(bucket):
    ts = sorted(t for t, _ in bucket)
    rs = sorted(r for _, r in bucket)
    return ts[len(ts) // 2], rs[len(rs) // 2]


def _slopes_over_window(ts, rs, dt_win=2.0):
    """按**固定的 ΔT**（不是相邻两点）求 |dR/dT|，返回 [(下标, 斜率)]。"""
    out = []
    j = 0
    n = len(ts)
    for i in range(n):
        if j < i:
            j = i
        while j + 1 < n and ts[j] - ts[i] < dt_win:
            j += 1
        if j > i and ts[j] > ts[i]:
            out.append(((i + j) // 2, abs((rs[j] - rs[i]) / (ts[j] - ts[i]))))
    return out


def _normal_state_ref(pts, zero_level=0.01, knee_frac=0.2, hold=3, reach_k=30.0):
    """正常态电阻 R_n（Ω）：转变**陡升段上沿**那一带的 R 中值。"""
    pts = sorted(pts)
    if len(pts) < 20:
        return None
    ts = [t for t, _ in pts]
    rs = _median_filter([r for _, r in pts], 9)
    rmax = max(rs)
    if rmax <= zero_level:
        return None
    lo_r, hi_r = 0.1 * rmax, 0.9 * rmax
    slopes = _slopes_over_window(ts, rs, 2.0)
    if len(slopes) < 8:
        return None
    cand = [j for j, (i, _s) in enumerate(slopes) if lo_r <= rs[i] <= hi_r]
    if not cand:
        return None
    ipk = max(cand, key=lambda j: slopes[j][1])
    peak = slopes[ipk][1]
    if peak <= 0:
        return None
    tpk = ts[slopes[ipk][0]]
    cut = ts[-1] - 0.25 * (ts[-1] - ts[0])     # 最高温那 1/4 段当「正常态」估背景斜率
    bg = sorted(s for i, s in slopes if ts[i] >= cut)
    b_bg = bg[len(bg) // 2] if bg else 0.0
    thr = max(knee_frac * peak, 1.5 * b_bg)
    knee_i, run = None, 0
    for j in range(ipk, len(slopes)):
        if slopes[j][1] <= thr:
            run += 1
            if run >= hold:                    # 连续 hold 个点都平了才算离开陡升段
                knee_i = slopes[j - hold + 1][0]
                break
        else:
            run = 0
    if knee_i is None:
        knee_i = next((i for i, t in enumerate(ts) if t >= tpk + reach_k), None)
    elif ts[knee_i] > tpk + reach_k:
        knee_i = next((i for i, t in enumerate(ts) if t >= tpk + reach_k), None)
    if knee_i is None:
        return None
    tk = ts[knee_i]
    band = sorted(rs[i] for i, t in enumerate(ts) if tk - 1.0 <= t <= tk + 3.0)
    if not band:
        return None
    ref = band[len(band) // 2]
    return ref if ref > zero_level else None


def _tc_values(ds, r_role, ref_temp=100.0, onset_frac=0.9, zero_frac=0.1):
    """Tc onset / zero（K）：**正常态电阻的 90% / 10% 两个点**。

    · R_n  ：转变陡升段上沿的正常态电阻（`_normal_state_ref`）
    · onset：从高温往低温扫，R 第一次 ≤ `onset_frac × R_n`（默认 90%）的温度
    · zero ：同一趟扫描，R 第一次 ≤ `zero_frac × R_n`（默认 10%）的温度

    两个数都相对**同一个** R_n，所以 onset 永远高于 zero。老写法是「0.9×R(100 K)」
    + 固定 0.01 Ω，参考点写死在 100 K：遇到高 Tc 样品（Bi2223，Tc≈110 K）时
    100 K 已在超导态，R(100 K)≈1e-4 Ω，0.9×R 反而低于 0.01 Ω —— 图上出现
    「Tc zero 比 onset 还高」。改成比例判据后不再依赖「100 K 在哪儿」。

    两处保守处理：
      · 数据里没有 ~100 K（只扫了一段低温，比如 2–50 K）→ 返回 None，不硬凑
        （否则会在一条没有转变的曲线上编出个 Tc，还把放大图放到曲线起点）。
      · 找不到像样的转变（多半是坏通道）→ 退回老写法出个数。不能返回 None：
        放大图的位置只靠 onset，返回 None 会让那张图缺失，而幻灯片清单里写着它。
    """
    T = (ds.get('roles') or {}).get('temp')
    R = (ds.get('roles') or {}).get(r_role)
    if not T or not R or len(T) < 3:
        return None, None
    pts = sorted((t, r) for t, r in zip(T, R) if t is not None and r is not None)
    if len(pts) < 3:
        return None, None
    ref = [r for t, r in pts if abs(t - ref_temp) <= 5]
    if not ref:
        return None, None
    pts = _bin_by_temp(pts)
    if len(pts) < 3:
        return None, None
    rn = _normal_state_ref(pts)
    if rn is not None:
        onset = zero = None
        for t, r in reversed(pts):
            if onset is None and r <= onset_frac * rn:
                onset = t
            if zero is None and r <= zero_frac * rn:
                zero = t
        return onset, zero
    # ---- 找不到转变：退回老写法（R(100 K) 当参考、0.01 Ω 当零）----
    rref = sum(ref) / len(ref)
    onset = zero = None
    for t, r in reversed(pts):
        if onset is None and r <= onset_frac * rref:
            onset = t
        if zero is None and r <= 0.01:
            zero = t
    return onset, zero


def _otpu_name(otpu):
    """`IV@T.otpu` → `IV@T`；`""` → None（**明写「不套模板」**，用 Origin 默认图）"""
    if not otpu:
        return None
    return otpu[:-len('.otpu')].strip() if otpu.lower().endswith('.otpu') else otpu


def _order_merged(datasets):
    """合并成一本时数据集的排队：**首点温度降序**（降温在前、升温在后）。

    参考件里就是 A/B = 降温、C/D = 升温。按**数据自己的首点温度**定，不看文件名 ——
    文件名会写 `120K-10K` / `10K-120K`，也可能像 `300K-2K` 那样根本没扫到底。
    """
    def keyf(ds):
        t = ds.get('t_first')
        return (t is None, -(t or 0))
    return sorted(datasets, key=keyf)


def _pick_ds(on, datasets, where, what):
    """`on:` 选数据集 → 1-based 下标。

    写数字就是第几份（1 = 合并后的第一份 = 降温那批）；也可以写
    **`warm` / `cool`** —— 按数据自己解析出来的升降温段选（参考件里那张 RT 放大图
    画的就是 `warm up` 那一条）。该段不存在时退回**最后一份/第一份**，不报错：
    一个组只测了降温是常态，不该因此整份 spec 跑不动。
    """
    if isinstance(on, str):
        want = {'warm': 'warm up', 'warmup': 'warm up', 'warm up': 'warm up',
                'cool': 'cool down', 'cooldown': 'cool down', 'cool down': 'cool down'}.get(
                    on.strip().lower())
        if want is None:
            raise ValueError(f'{where} 的 {what} 里 on={on!r} 看不懂'
                             f'（写数字、warm 或 cool）')
        hit = [i for i, ds in enumerate(datasets, 1) if (ds.get('trend') or '') == want]
        return hit[0] if hit else (len(datasets) if want == 'warm up' else 1)
    i = int(on)
    if not 1 <= i <= len(datasets):
        raise ValueError(f'{where} 的 {what} 里 on={i} 超范围'
                         f'（这批只有 {len(datasets)} 个数据集）')
    return i


def _ann_texts(anns, datasets, where, what, dctx, expand, log=None):
    """把 annotations 展开成 [{obj, text}]：**数字现算**后回填 ctx。

    模板里那两行 Tc 是**写死的旧数**（RT.otpu 里就是 `= 109.9 K`），得覆盖掉。
    `dctx(i, ds)` / `expand` 由调用方给（它们是 build_structure 里的闭包）。
    """
    out = []
    for ann in (anns or []):
        i = _pick_ds(ann.get('on', 1), datasets, where, what)
        c = dict(dctx(i, datasets[i - 1]))
        if '{tc_onset' not in ann['text'] and '{tc_zero' not in ann['text']:
            out.append(dict(obj=ann.get('obj') or 'Text',text=expand(ann['text'],_ctx(c))))
            continue
        role = expand((ann.get('source') or {}).get('role') or '{r}', c)
        o_, z_ = _tc_values(datasets[i - 1], role)
        if o_ is None and log:
            log(f'    [提示] {datasets[i - 1].get("label")}: 算不出 Tc '
                f'（数据里没有完整的转变段？），标注里写 `--`')
        # 预格式化成字符串再交出去：算不出来就写 `--`，
        # 别让 `{tc_onset:.1f}` 撞上 None（那会直接报 unsupported format）
        c['tc_onset'] = f'{o_:.1f}' if o_ is not None else '--'
        c['tc_zero'] = f'{z_:.1f}' if z_ is not None else '--'
        out.append(dict(obj=ann.get('obj') or 'Text', text=expand(ann['text'], _ctx(c))))
    return out


def build_structure(st, datasets, global_ctx, reg, renames=None, log=None, notes=None):
    """递归展开 structure 树 → (tables, graphs)

    返回的 tables/graphs 比平铺路径多两个字段：
      lname —— Origin 窗口名（**按所在文件夹作用域**，可跨文件夹重名）
      path  —— 这张表/这张图要落进的 PE 文件夹路径（如 "/G1/ch1 23V/"）
    `name` 仍是全局唯一的键，`{graph}` 文件名和 deck.items[].graph 用它。
    """
    from . import templates as tmod

    tables, graphs = [], []

    def walk(level, ctx, folder_path):
        kind = level.get('kind', 'folder')
        # ⚠ `instances` **没写** = 这一层自己算一层（最外面那个合成根就是这样）；
        #   `instances: []` = **一个实例都没有**（比如面板上一组都没加）→ 这一层什么也不出。
        #   写成 `or [{}]` 会把「空」兜成「一个空实例」，于是名字里的 `{i}` 无定义，
        #   一路炸成裸 KeyError（2026-10-12 p17 边界 1 抓到的）。
        insts = level.get('instances')
        if insts is None:
            insts = [{}]
        for inst in insts:
            lctx = _merge_ctx(ctx, inst)

            # Optional channel instances are emitted by the GUI for backwards
            # compatible structure specs.  An empty value means this group is
            # genuinely single-channel; do not create a phantom Origin folder.
            skip_key = inst.get('skip_if_empty')
            if skip_key:
                value = lctx.get(skip_key)
                if value is None or not str(expand(str(value), _ctx(lctx))).strip():
                    continue

            if kind == 'folder':
                raw = expand(level.get('name', ''), _ctx(lctx))
                # 名字留空 = 不新增一层（最外那层合成根就是这样，工程名本身就是顶层）
                if not raw:
                    for ch in (level.get('children') or []):
                        walk(ch, lctx, folder_path)
                    continue
                safe = file_safe(raw)
                if renames is not None and safe != raw:
                    renames.append((raw, safe))
                for ch in (level.get('children') or []):
                    walk(ch, lctx, folder_path + safe + '/')
                continue

            if kind != 'book':
                raise ValueError(f'structure 里的 kind 只能是 folder 或 book，收到 {kind!r}')

            _walk_book(level, lctx, folder_path)

    def _walk_book(level, lctx, folder_path):
        """一个 book 节点 → **每个模板各一本书**，各自放在 `<序号>. <模板>/` 子文件夹里。

        这样 spec 的写法不用变（还是写 graphs.templates 一串名字），第三层由引擎自己长出来；
        界面的 spec_writer 也就不用跟着改。

        刻意的偏离：用户工程里每个模板文件夹都放一份 `<模板> original data`（原始导入），
        那是手工习惯 —— 自动化里按模板复制原始表纯属浪费，原始导入留在通道层一份就够。
        """
        gspec = level.get('graphs') or {}
        tnames = list(gspec.get('templates') or [])
        # 留**原文**，到每个 dataset 里再展开 —— 它通常含 {ds.label}/{stem}，
        # 在这儿展开会因为还没有 ds 而报「占位符没定义」
        sheet_t = level.get('sheet_name', '{stem}')
        own = level.get('columns') or []
        where = f'structure 节点 {level.get("id")!r}'

        def ds_ctx(tname, ds):
            c = _merge_ctx(lctx, {})
            c['ds'] = ds_ns(ds)
            for k in _DS_FIELDS:
                c[k] = ds.get(k)
            c['template'] = tname
            return _ctx(c)

        if not tnames:
            # 没挂模板：退化成「就在通道文件夹里放一本原始表」
            _emit_book(own, level.get('name', '{id}'), sheet_t, folder_path,
                       lctx, datasets, tables, graphs, where=where)
            return

        # `data:` 写在这层实例上（或更上面的某一层）：{模板名: [选择器]}
        sel = lctx.get('data')
        if isinstance(sel, dict):
            extra = [k for k in sel if k not in tnames]
            if extra:
                raise ValueError(f'{where} 的 data: 里有这层**没挂**的模板 {extra}；'
                                 f'这层挂的是 {list(tnames)}（多半是拼错了名字）')

        # 模板文件夹的序号：默认按勾选顺序 1./2./3.，但数据文件夹上写着几号就用几号
        # （用户的命名习惯：`2. IV@T` 跟实验步骤号一致）—— 不写 folder_index 就完全照旧
        fidx = gspec.get('folder_index') or {}

        for idx, tname in enumerate(tnames, 1):
            sel_ds = _select_datasets(datasets, sel, tname, where)
            if not sel_ds:
                # 明写空表 = 这个组没有这个模板的数据 —— 整本跳过（不建空表、不建空图），
                # 但**记一笔**，免得你以为生成了其实被跳过了
                if notes is not None:
                    notes.append(f'{folder_path} 没挂模板 {tname!r} 的数据（data: 里写了空表），'
                                 f'整本跳过')
                continue
            rec = tmod.graph_spec(tname, reg)
            _check_fits(sel_ds, tname, reg, lctx, where)
            pair_rejected = False
            if rec.get('pair_validation'):
                from .analysis import pair_issues
                issues = pair_issues(sel_ds, rec['pair_validation'])
                if issues:
                    pair_rejected = True
                    rec = dict(rec, extra_graphs=[], columns=[])
                    message = f'{folder_path} {tname}: raw curves only; ' + '; '.join(issues)
                    if notes is not None:
                        notes.append(message)
                    if log:
                        log('    [analysis skipped] ' + message)
            if rec.get('merge') and own:
                # 合并型的表**列位是固定的**（RT 模板要 A=T B=R C=T D=R，图里的
                # Tc 标注按列位取数）。节点再塞自己的列就会把列位顶偏 ——
                raise ValueError(
                    f'{where} 挂了合并型模板 {tname!r}，但节点上还声明了自己的 columns ——\n'
                    f'  合并的表由配方说了算（列位不能顶偏），把那几列挪进配方里。')
            # 模板文件夹名 = `<序号>. <配方名>`（用户工程里就是 `1. RT/` `2. IV@T/`）。
            # ⚠ 用**配方名**（tname）不是 .otpu 名 —— 两者可以不一样：
            #   配方 `contact` 用的其实是 `IV.otpu` 那个模板，文件夹该叫 contact。
            archive_paths = gspec.get('archive_paths') or {}
            archive_path = archive_paths.get(tname)
            if archive_path:
                path = folder_path + str(archive_path).strip('/') + '/'
            else:
                tpl_dir = file_safe(expand(tname, _ctx(dict(lctx, template=tname))))
                path = folder_path + f'{fidx.get(tname, idx)}. {tpl_dir}/'

            # 列 = 本节点自己声明的 + **本模板**配方带来的（各自一本书，不混在一起）
            rec_cols = tmod.book_columns([tname], reg, lctx, log=log)
            if pair_rejected:
                rec_cols = []
            if own:
                merged = [dict(c) for c in own] + \
                    [c for c in rec_cols if c['name'] not in {o['name'] for o in own}]
            else:
                merged = rec_cols
            if not rec.get('merge'):
                letters = tmod.letters_for(merged)
                # ⚠ 把配方 labtalk 里的**列名**换成 Origin 列字母（写死字母的话列序一变就全错）
                for c in merged:
                    if c.get('labtalk'):
                        c['labtalk'] = tmod.to_labtalk(c['labtalk'], letters)
            # merge 模式**不能在这儿换字母**：列名里还有 `{n}` 没展开，
            # 换出来所有数据集都会指到第一批的列。那边是逐数据集展开完再换（_emit_book）。

            book_t = rec['book_name']
            book_context = dict(lctx, template=tname)
            book_context.setdefault('measurement', sel_ds[0].get('label') or 'measurement')
            book_key = path + expand(book_t, _ctx(book_context))
            _emit_book(merged, book_t, sheet_t, path, lctx,
                       sel_ds, tables, graphs,
                       where=where, book_key=book_key, tname=tname,
                       rec=rec, ds_ctx=ds_ctx, level_graphs=gspec,
                       cols_per_ds=rec.get('columns_per_dataset') if rec.get('merge') else None)

            if gspec.get('original_data'):
                # 同一个模板文件夹里再放一本 `<模板名> original data`：原始列**原样搬入**，
                # 表名用完整文件名（`IV 80K`）。用户手工就是这么存的，回头查原始数方便。
                # 表名用**完整文件名**（`IV 80K`）—— 参考件里就是这么分表的，
                # 而处理过的那本表名是短标签（`80K`）
                _emit_book([{'source': {'from_input': 'all'}}],
                           f'{tname} original data', '{ds.source_label}', path, lctx,
                           sel_ds, tables, graphs, where=where,
                           book_key=path + f'{tname} original data',
                           tname=None, rec=None, ds_ctx=ds_ctx)

    def _emit_book(cols_spec, book_t, sheet_t, path, lctx, datasets, tables, graphs,
                   where='', book_key=None, tname=None, rec=None, ds_ctx=None,
                   level_graphs=None, cols_per_ds=None):
        """把一本工作簿（含它各数据集对应的表）加进计划；挂了模板的还会出图。

        两种排法：
          · 默认 —— **一个数据集一张表**（IV@T 那种，每张表一个温度）
          · 配方写了 `merge: true` —— **所有数据集并进一张表**，列按数据集重复：
            RT 那样把降温/升温并排（A:T B:R#cool down C:T D:R#warm up）。
            不并的话一张图只能画一个文件，而且图里的 Tc 标注会指错列。
        """
        ctx0 = _ctx(dict(lctx, template=tname)) if tname else _ctx(dict(lctx))
        ctx0.setdefault('measurement', datasets[0].get('label') or 'measurement')
        book_name = expand(book_t, ctx0)
        key = book_key or (path + book_name)
        merge = bool(rec and rec.get('merge'))

        def dctx(i, ds):
            """第 i 个（从 1 起）数据集的上下文 —— 合并时列名/曲线靠 `{n}` 区分"""
            c = ds_ctx(tname, ds) if ds_ctx else _ctx(dict(lctx))
            return _merge_ctx(c, {'n': i}) if merge else c

        sheet_names = {}          # id(ds) -> 这个数据集落在哪张表（合并时全一样）
        if merge:
            if rec.get('merge_order') == 'field':
                if any('field_oe' not in ds.get('conditions', {}) for ds in datasets):
                    raise ValueError('RT@H requires measured or explicit conditions.field_oe')
                datasets = sorted(datasets, key=lambda ds: (ds['conditions']['field_oe'],
                    ds['conditions'].get('repeat', 1), -(ds.get('t_first') or 0)))
            else:
                datasets = list(datasets) if rec.get('merge_order') == 'input' else _order_merged(datasets)
            cols_all = []
            # 铺两段：先「每个数据集一组」（T,R,T,R…），再「尾巴」（导数列排在最后）——
            # 参考件就是这么排的：A:T B:R C:T D:R E:Derivative Y1
            envs = {}
            for group in (cols_per_ds or [], cols_spec):
                if not group:
                    continue
                for i, ds in enumerate(datasets, 1):
                    env = envs.get(i)
                    if env is None:
                        env = envs[i] = compute.build_env(ds['roles'], ds['half'], {})
                        # 新 env 出生时先把**已经物化过的列**种进去（不然晚出生的
                        # env2 看不到 env1 早先算的 R1 —— RH 的 Rxy 需要跨数据集引用）
                        env.update({c['name']: c['values'] for c in cols_all})
                    got = _materialize_columns(group, ds, dctx(i, ds), where=where,
                                               offset=len(cols_all), env=env)
                    cols_all += got
                    # 新列**广播进其他数据集的 env**：合并型配方里跨数据集引用要用
                    # （RH 的 `Rxy=(R1−R2)/2`：算 Rxy1 时 env1 里得有 R2、Rxy2 时 env2 里得有 R1）。
                    # 只加列名、不动各 env 自己的 roles（role 是各数据集自己那批的值）。
                    for j, e in envs.items():
                        if e is not env:
                            e.update({c['name']: c['values'] for c in got})
            # 列名→列字母要**在所有列都排好之后**统一换（名字里已经展开成 T1/R1/dR1…，
            # 每个数据集的名字不同，不会串）
            letters = {c['name']: c['letter'] for c in cols_all}
            for c in cols_all:
                if c.get('labtalk'):
                    c['labtalk'] = tmod.to_labtalk(c['labtalk'], letters)
            sheet = expand(rec.get('merge_sheet') or '{template}', ctx0)
            tables.append(dict(book=key, sheet=sheet, dataset=datasets[0],
                               columns=cols_all, lname=book_name, path=path))
            for ds in datasets:
                sheet_names[id(ds)] = sheet
        else:
            for ds in datasets:
                c = ds_ctx(tname, ds) if ds_ctx else _ctx(dict(lctx))
                cols = _materialize_columns(cols_spec, ds, c, where=where)
                sname = expand(sheet_t, c)
                tables.append(dict(book=key, sheet=sname, dataset=ds,
                                   columns=cols, lname=book_name, path=path))
                sheet_names[id(ds)] = sname

        if not tname or rec is None:
            return

        def add_graph(tmpl, sheet_name, c, gname, axis, series, anns=None,
                      deck=True, deck_only=False, axis_titles=None):
            rel = _materialize_graph(
                dict(sheet={'book': key, 'sheet': sheet_name},
                     series=series, axis=axis or {},
                     template=tmpl,
                     font=rec.get('font', 'Arial')),
                c, tables, key=gname)
            gc = dict(rel)
            gc['lname'] = gname
            gc['path'] = path
            gc['legend_position'] = rec.get('legend_position')
            if axis_titles:
                gc['axis_titles'] = dict(axis_titles)
            gc['name'] = path + gname        # 全局唯一的键（带路径）
            # IV 家族的图要能被 `iv_x` 选项改轴（见 _apply_iv_x）：模板里挂 iv_family: true
            gc['iv_family'] = bool((rec or {}).get('iv_family'))
            if anns:
                # 图上要写的标注（模板里写死的那两行 Tc 靠它覆盖）
                gc['annotations'] = anns
            # deck: 进不进 PPT；deck_only: **只在出 PPT 时临时建、不写进工程**
            gc['deck'] = bool(deck)
            gc['deck_only'] = bool(deck_only)
            graphs.append(gc)

        # 图名：**节点上写了就以节点为准**，没写才用配方的默认。
        # 配方给默认（模板自己最清楚该叫 `80 K` 还是 `RT`），但某个节点想覆盖也行。
        gname_t = ((level_graphs or {}).get('name') or rec['graph_name'])
        if merge:
            # 合并模式：series 里每条对**每个数据集**展开一遍（`{n}` 指到那批列），
            # 于是「一条图两条曲线」= 降温一条、升温一条
            series = []
            for i, ds in enumerate(datasets, 1):
                c = dctx(i, ds)
                for s in (rec.get('series') or []):
                    series.append(dict(
                        x=expand(s['x'], c), y=expand(s['y'], c),
                        color=s.get('color', i),
                        legend=expand(s.get('legend', s['y']), c)))
            c1 = dctx(1, datasets[0])
            # 图上的标注（Tc onset/zero 那两行）：数字现算回填 ctx，
            # 模板里那两行是**写死的旧数**（RT.otpu 里就是 `= 109.9 K`），得覆盖掉
            anns = _ann_texts(rec.get('annotations'), datasets, where, 'annotations',
                              dctx, expand, log=log)
            try:
                gname = expand(gname_t, c1) if '{' in gname_t else gname_t
            except Exception as e:
                gname = datasets[0].get('label') or tname
                if log:
                    log(f'    [提示] 模板 {tname!r} 的图名展开失败（{e}），改用 {gname!r}')
            add_graph(rec['template'], sheet_names[id(datasets[0])], c1, gname,
                      rec['axis'], series, anns, deck=rec.get('deck', True),
                      axis_titles=rec.get('axis_titles'))
            # 同一本工作簿上再挂几张图（dR/dT 和放大图就是 RT 那两张，跟 RT 同夹）
            for eg in (rec.get('extra_graphs') or []):
                i = _pick_ds(eg.get('on', 1), datasets, where, 'extra_graphs')
                c = dctx(i, datasets[i - 1])
                ename = expand(eg.get('name') or eg.get('graph_name') or '{template}', c)
                # 附加图默认**继承配方的轴设置**（RT 那条的细档步长就在配方里），
                # 自己写了 axis: 的地方以自己为准
                ax = dict(rec.get('axis') or {})
                ax.update(eg.get('axis') or {})
                if eg.get('zoom'):
                    # 放大图：窗口跟着 Tc 走（onset−left … onset+right）。
                    # 只把窗口里的点交给轴算法 → 两个轴都按窗口内的数据自适应
                    # （参考件那张放大图的刻度 x 40/60/80、y 0.0–0.4 就是这么来的）
                    z = eg['zoom']
                    role = expand((eg.get('source') or {}).get('role') or '{r}', c)
                    onset, _zero = _tc_values(datasets[i - 1], role)
                    if onset is None:
                        if log:
                            log(f'    [跳过] {where} 的 {ename}：算不出 Tc，定不了放大窗口')
                        continue
                    lo = onset - float(z.get('left', 50))
                    hi = onset + float(z.get('right', 10))
                    T = (datasets[i - 1].get('roles') or {}).get('temp') or []
                    if not any(lo <= t <= hi for t in T):
                        if log:
                            log(f'    [跳过] {where} 的 {ename}：窗口 {lo:.0f}–{hi:.0f} K 里没有点')
                        continue
                    pf = dict(ax.get('points') or {})
                    pf['x'] = [lo, hi]
                    ax['points'] = pf
                sers = [dict(x=expand(s['x'], c), y=expand(s['y'], c),
                             color=s.get('color', 1),
                             legend=expand(s.get('legend', s['y']), c))
                        for s in (eg.get('series') or [])]
                # 附加图自己的标注：套同一张模板时（放大图套 RT.otpu）得写一遍，
                # 不然模板里那两行**写死的** Tc 老数会跟着出现在放大图上
                # （参考件那张放大图上是没有的 → 配方里把它写成空串）
                eg_anns = _ann_texts(eg.get('annotations'), datasets, where,
                                     f'{ename} 的 annotations', dctx, expand, log=log)
                add_graph(_otpu_name(eg.get('otpu')), sheet_names[id(datasets[i - 1])], c,
                          ename, ax, sers, eg_anns or None,
                          deck=eg.get('deck', True), deck_only=eg.get('deck_only', False),
                          axis_titles=eg.get('axis_titles') or rec.get('axis_titles'))
            return

        for ds in datasets:
            c = ds_ctx(tname, ds)
            try:
                gname = expand(gname_t, c) if '{' in gname_t else gname_t
            except Exception as e:
                # 比如配方写了 {ds.temp:.0f} 但这批数据没有 Temp 列 —— 退回数据集标签
                gname = ds.get('label') or tname
                if log:
                    log(f'    [提示] 模板 {tname!r} 的图名展开失败（{e}），改用 {gname!r}')
            # A repeated measurement can share the same temperature and
            # therefore the template's default graph name (for example
            # ``50 K`` and ``50 K-2``).  Keep the normal legacy name for the
            # first trace, but make the repeat explicit instead of allowing
            # two Origin graph keys to collide.
            existing = {g.get('name') for g in graphs}
            candidate = path + gname
            if candidate in existing:
                suffix = ds.get('label') or ds.get('stem') or ds.get('id')
                gname = f'{gname} ({suffix})'
                if log:
                    log(f'    [提示] 重复图名 {candidate!r}，改为 {gname!r}')
            add_graph(rec['template'], sheet_t, c, gname, rec['axis'], rec['series'],
                      deck=rec.get('deck', True), axis_titles=rec.get('axis_titles'))

    walk({'kind': 'folder', 'name': '', 'children': st.get('levels') or []},
         dict(global_ctx), '/')
    return tables, graphs


def _materialize_graph(gspec, ctx, tables, key=None):
    """由一条图声明 + 上下文造出一张图的计划。

    `key` 是全局唯一的图键；不传就用 gspec['name'] 展开。
    平铺 spec 的 build_graphs 也走这里，两条路的行为才对得上。
    """
    book = expand(gspec['sheet']['book'], ctx)
    sheet = expand(gspec['sheet']['sheet'], ctx)
    name = expand(key if key is not None else gspec['name'], ctx)

    table = _find_table(tables, book, sheet)
    if table is None:
        raise KeyError(f'图 {name!r} 指向的表 {book}/{sheet} 不存在；'
                       f'现有: {sorted((t["book"], t["sheet"]) for t in tables)}')

    by_name = {c['name']: c for c in table['columns']}
    series = []
    for s in gspec['series']:
        for col in (s['x'], s['y']):
            if col not in by_name:
                raise KeyError(f'图 {name!r} 引用了表里没有的列 {col!r}；'
                               f'可用: {sorted(by_name)}')
        series.append(dict(x=s['x'], y=s['y'],
                           xletter=by_name[s['x']]['letter'],
                           yletter=by_name[s['y']]['letter'],
                           color=s.get('color'), legend=s.get('legend', s['y']),
                           type=s.get('type', '?'), symbol=s.get('symbol')))
    return dict(name=name, book=book, sheet=sheet, table=table,
                template=gspec.get('template', 'LINE'),
                font=gspec.get('font', 'Arial'),
                axis=gspec.get('axis') or {},
                series=series)


# ------------------------------------------------------------------ 出图

def _combo_ctx(global_ctx, datasets, combo):
    """把 for_each/repeat 的一个组合变成占位符作用域。

    特例：键 `ds` 的取值是 dataset 的 **id**，会被解析成 dataset 对象，
    于是 `{ds.label}`、`{ds.id}` 以及平铺的 `{label}`、`{half}` 全都能用。
    """
    ctx = _ctx(dict(global_ctx))
    for k, v in combo.items():
        if k == 'ds':
            ds = next((d for d in datasets if d.get('id') == v), None)
            if ds is None:
                raise KeyError(f'for_each/repeat 里的 ds: {v!r} 不是任何 dataset 的 id；'
                               f'可用: {[d.get("id") for d in datasets]}')
            ctx['ds'] = ds_ns(ds)
            for kk in _DS_FIELDS:
                ctx[kk] = ds.get(kk)
        else:
            ctx[k] = v
    return ctx


def build_graphs(gspec, tables, global_ctx, datasets):
    """展开 graphs：for_each 的笛卡尔积 × variants"""
    for_each = gspec.get('for_each') or {}
    keys = list(for_each.keys())
    combos = [dict(zip(keys, vals))
              for vals in itertools.product(*(for_each[k] for k in keys))] or [{}]

    variants = gspec.get('variants') or {}
    graphs = []
    for combo in combos:
        for vname, vspec in variants.items():
            ctx = _combo_ctx(global_ctx, datasets, combo)
            ctx['variant'] = vname
            gname = expand(gspec['name'], ctx)
            one = dict(gspec)
            one['series'] = vspec['series']
            # 和平铺路径共用同一个构造器，两条路就不会各走各的
            graphs.append(_materialize_graph(one, ctx, tables, key=gname))
    return graphs


def _find_table(tables, book, sheet):
    for t in tables:
        if t['book'] == book and t['sheet'] == sheet:
            return t
    return None


# ------------------------------------------------------------------ 幻灯片

def build_slides(dspec, graphs, global_ctx, datasets):
    """展开 deck.slides：带 repeat 的按笛卡尔积展开成多页"""
    gn = {g['name'] for g in graphs}
    slides = []
    for s in (dspec.get('slides') or []):
        rep = s.get('repeat') or {}
        keys = list(rep.keys())
        combos = [dict(zip(keys, vals))
                  for vals in itertools.product(*(rep[k] for k in keys))] or [{}]
        for combo in combos:
            ctx = _combo_ctx(global_ctx, datasets, combo)
            slide = {'kind': s['kind'], 'raw': s}
            if s.get('header'):
                slide['header'] = expand(s['header'], ctx)
            if s.get('tag') is not None:
                slide['tag'] = expand(s['tag'], ctx)
            if s['kind'] == 'title':
                # 标题优先取本页的，其次取 job 里的（这样普通情况不用在每页重复写）
                slide['title'] = expand(s.get('title') or global_ctx.get('title') or '', ctx)
                slide['subtitle'] = expand(s.get('subtitle') or global_ctx.get('subtitle') or '', ctx)
                # 标题下面那行小字（`@ 102PPMS` 之类），跟标题同框、字号小一档
                if s.get('note'):
                    slide['note'] = expand(str(s['note']), ctx)
            elif s['kind'] == 'text':
                slide['text'] = expand(s.get('text', ''), ctx)
                slide['xy'] = s.get('xy')
            elif s['kind'] == 'graphs':
                items = []
                for it in (s.get('items') or []):
                    gname = expand(it['graph'], ctx)
                    if gname not in gn:
                        raise KeyError(f'幻灯片引用了不存在的图 {gname!r}；'
                                       f'可用的图: {sorted(gn)}')
                    items.append(dict(graph=gname,
                                      caption=expand(it['caption'], ctx) if it.get('caption') else None,
                                      row=it.get('row'), col=it.get('col')))
                if len(items) > (s.get('grid') or [1, 1])[0] * (s.get('grid') or [1, 1])[1]:
                    raise ValueError(f"页 grid={s.get('grid')} 装不下 {len(items)} 张图")
                slide['grid'] = tuple(s.get('grid') or [1, 1])
                slide['items'] = items
            else:
                raise ValueError(f'不认识的 slide kind: {s["kind"]!r}（支持 title/text/graphs）')
            slides.append(slide)
    return slides


# ------------------------------------------------------------------ 顶层

_IV_X_MODES = ('full', 'positive', 'both')


def _positive_axis(axis):
    """把 IV 图的轴改成「只要正支」：样本只留 x>=0，x 下界钉在 0。

    这就是 2026-12-03 之前那条配方里的 `points: {x: ">=0"}` + `clamp: {min: 0}`
    （老脚本的 positive_only）。现在不写死在配方里，由 `iv_x` 选项决定。
    """
    out = dict(axis or {})
    pts = dict(out.get('points') or {})
    pts['x'] = '>=0'
    out['points'] = pts
    x = dict(out.get('x') or {})
    x['clamp'] = dict(x.get('clamp') or {}, min=0)
    out['x'] = x
    return out


def _apply_iv_x(spec, graphs, slides):
    """按 spec 的 `iv_x` 处理 IV 图的 x 轴：整条 / 只要正支 / 两者。

    · `full`（默认）—— 什么也不做，−I…+I 整条回线
    · `positive`    —— 所有 IV 图都只画正支（跟 2026-12-03 之前的行为一样）
    · `both`        —— **工程里保留整条**，另外给每张 IV 图做一份「只正支」的
      `deck_only` 副本，并把幻灯片指向副本：Origin 里看整条回线，PPT 里是 +I 区。

    `both` 的副本只在出 PPT 时临时构建，不写进 .opju（跟 RT 放大图同一套机制）；
    `deck: false` 的图（不进 PPT 的那几种）不生成副本。
    """
    mode = str(spec.get('iv_x') or 'full').strip().lower()
    if mode not in _IV_X_MODES:
        raise ValueError(f'iv_x 只能写 {_IV_X_MODES}，收到 {spec.get("iv_x")!r}')
    if mode == 'full':
        return
    iv = [g for g in graphs if g.get('iv_family') and not g.get('deck_only')]
    if mode == 'positive':
        for g in iv:
            g['axis'] = _positive_axis(g.get('axis'))
        return
    # both：工程留整条，PPT 用正支副本
    rename = {}
    for g in iv:
        if not g.get('deck', True):
            continue
        dup = copy.deepcopy(g)
        dup['name'] = g['name'] + ' (+I)'
        dup['lname'] = (g.get('lname') or g['name']) + ' (+I)'
        dup['axis'] = _positive_axis(g.get('axis'))
        dup['deck_only'] = True
        dup['deck'] = True
        dup['_deck_variant_of'] = g['name']
        graphs.append(dup)
        rename[g['name']] = dup['name']
    for s in slides:
        for it in (s.get('items') or []):
            if it.get('graph') in rename:
                it['graph'] = rename[it['graph']]


def build_plan(spec, spec_path=None):
    """把 spec 变成完整的、可直接消费的计划"""
    global_ctx = Ctx()
    job = spec.get('job') or {}
    name = job.get('name', 'job')
    outdir = job.get('outdir') or (os.path.dirname(os.path.abspath(spec_path)) if spec_path else '.')

    d = job.get('date', 'auto')
    if d in (None, 'auto'):
        today = datetime.date.today()
    else:
        today = datetime.datetime.strptime(str(d), '%Y%m%d').date()

    global_ctx.update(
        job=name,
        outdir=outdir,
        date=today.strftime('%Y%m%d'),
        date_dots=f'{today.year}.{today.month}.{today.day}',
        date_dash=today.strftime('%Y-%m-%d'),
        sample_label=job.get('sample_label', ''),
        title=job.get('title', ''),
        subtitle=job.get('subtitle', ''),
        spec_path=os.path.abspath(spec_path) if spec_path else '',
    )

    fmt = (spec.get('input') or {}).get('format', {})
    # 登记表要在读数据**之前**拿到：数据集可以写 `profile:` 指定自己的输入档案
    # （一个 run 里 8 列的 IV 和 11 列的 RT 并存），查档案得靠它
    from . import templates as tmod
    reg = tmod.merge(tmod.load(), spec)
    datasets = dataio.build_all(spec, reg)
    for ds in datasets:
        ds.setdefault('_fmt', fmt)      # 写了 profile 的用档案自己的 fmt，别盖掉

    st = spec.get('structure')
    flat = spec.get('workbooks') or spec.get('graphs')
    if st and flat:
        raise ValueError('structure: 和 workbooks:/graphs: 只能二选一 —— '
                         'structure 是搭 Origin 层级用的，写了它就别再写平铺的工作簿/图')

    renames, notes = [], []
    if st:
        tables, graphs = build_structure(st, datasets, global_ctx, reg,
                                         renames=renames, notes=notes)
        _check_unique(tables, graphs)
    else:
        tables = []
        for wb in (spec.get('workbooks') or []):
            tables += materialize_workbook(wb, datasets, global_ctx)
        graphs = build_graphs(spec.get('graphs') or {}, tables, global_ctx, datasets) \
            if spec.get('graphs') else []
        # 平铺路径也补上这两个字段，下游（worksheet/pe_tree/deck）就能一视同仁：
        # 平铺 = 没有文件夹层级（path 为 None），窗口名就是自己的名字
        for t in tables:
            t.setdefault('lname', t['book'])
            t.setdefault('path', None)
        for g in graphs:
            g.setdefault('lname', g['name'])
            g.setdefault('path', None)

    slides = build_slides(spec.get('deck') or {}, graphs, global_ctx, datasets) \
        if spec.get('deck') else []

    # IV 图的 x 轴：整条 −I…+I 还是只要正支（工程里整条、PPT 用正支也支持）
    _apply_iv_x(spec, graphs, slides)

    outputs = {}
    for k, v in (spec.get('outputs') or {}).items():
        if k == 'png_width':
            outputs[k] = v
            continue
        # {graph} 要等逐图展开 —— 先拿哨兵占住，展开其余占位符，再还原
        s = str(v)
        sentinel = '\x00GRAPH\x00'
        s = expand(s.replace('{graph}', sentinel), global_ctx)
        outputs[k] = s.replace(sentinel, '{graph}')

    notes.extend((spec.get('audit') or {}).get('warnings') or [])
    return dict(spec=spec, ctx=global_ctx, datasets=datasets, tables=tables,
                graphs=graphs, slides=slides, outputs=outputs, renames=renames,
                notes=notes, deck=spec.get('deck') or {},
                runtime=spec.get('runtime') or {})


def _check_unique(tables, graphs):
    """图键全局唯一 + (文件夹, 窗口名) 唯一。

    ⚠ 这不是锦上添花：p6 探针实测 Origin **允许**同一文件夹里两张图有同样的长名，
    它不会替你报错，只会让后面按名字找图的那一步找错。所以得我们自己拦。
    """
    sheet_keys = set()
    for table in tables:
        key = (table['book'], table['sheet'])
        if key in sheet_keys:
            raise ValueError(f'duplicate worksheet identity: {key}; add dataset label or source line range')
        sheet_keys.add(key)
    seen = {}
    for g in graphs:
        if g['name'] in seen:
            raise ValueError(
                f'图键 {g["name"]!r} 重复了 —— 改 structure 里 graphs.name 的模板，'
                f'或者给该层加更多区分变量（比如带上 {{{{ch}}}} 或 {{{{ds.label}}}}）。\n'
                f'  图键要全局唯一：{{graph}} 文件名和 PPT 的 items[].graph 都靠它')
        seen[g['name']] = g

    at = {}
    for g in graphs:
        k = (g.get('path'), g.get('lname'))
        if k in at:
            raise ValueError(
                f'文件夹 {g.get("path")!r} 里有两张图都叫 {g.get("lname")!r}：\n'
                f'  {at[k]["name"]!r} 和 {g["name"]!r}\n'
                f'  Origin 不拦这种重名（实测），但后面按名字找图会找错 —— '
                f'把图名模板里叠上数据集，比如 "{{ds.label}} {{template}}"')
        at[k] = g


def output_path_for(template, graph_name):
    return template.replace('{graph}', graph_name)


def graph_points(g):
    """一张图的全部 (x, y) 样本（按 series 顺序拼接），供算轴范围/预演用。

    缺失值（None）直接剔掉 —— Origin 画图时也不画缺失点。
    """
    cols = {c['name']: c['values'] for c in g['table']['columns']}
    pts = []
    for s in g['series']:
        for x, y in zip(cols[s['x']], cols[s['y']]):
            if x is None or y is None or x != x or y != y:
                continue
            pts.append((x, y))
    return pts
