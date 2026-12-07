# -*- coding: utf-8 -*-
"""charts.py —— 坐标轴策略

`nice_step` / `axis_bounds` 从 iv2origin.py L52-73 **原样搬来，零改动**：
它们已经被用户的实际图验证过，改一个字符都会让新图与旧图不一致。
"""
import math


def nice_step(x, cands):
    """取离 x 最近的候选步长（对数距离）"""
    if x <= 0:
        return 1.0
    p = 10 ** math.floor(math.log10(x))
    best = p
    for m in cands:
        s = m * p
        if abs(math.log(s / x)) < abs(math.log(best / x)):
            best = s
    return float(best)


def axis_bounds(vals, target_divisions, cands):
    """给定样本，返回 (下界, 上界, 步长)。

    注意：**不做任何剪裁**。调用方要用 [0, max] 这种端点就必须自己先构造 vals ——
    原脚本正是这么干的（`axis_bounds([0, max(Is)], 3, CAND_X)`），
    这个「下界钉在 0」的行为是 spec 里的 `clamp.min`，不是本函数的职责。
    """
    lo, hi = min(vals), max(vals)
    span = hi - lo
    if span <= 0:
        span = max(abs(hi) * 0.1, 1e-9)
    step = nice_step(span / target_divisions, cands)
    b = math.floor(lo / step + 1e-9) * step
    e = math.ceil(hi / step - 1e-9) * step
    return b, e, step


# ---------------------------------------------------------------- 轴策略解析

DEFAULT_CANDS_X = [1, 2, 5]
DEFAULT_CANDS_Y = [1, 1.5, 2, 5, 10]


def resolve_axis(spec, points):
    """把 spec 里的轴策略 + 实际样本点 解析成 {'x': (lo, hi, step), 'y': (...)}。

    spec 的形状（每一段都可省）:
      points: {x: '>0', y: '>=0'}      —— 先按条件剔样本点（原脚本的 positive_only）
      x: {divisions: 3, candidates: [1,2,5], clamp: {min: 0}, override: {min,max,step}}
      y: {divisions: 2.5, candidates: [...]}

    ⚠ `clamp.min: 0` 承载的是原脚本 `axis_bounds([0, max(Is)], 3, CAND_X)` 那个
    「下界钉在 0」的行为 —— 少了它每张图的 x 轴都会变。

    points: [(x, y), ...]
    """
    spec = spec or {}
    pts = points
    pf = spec.get('points') or {}
    if pf:
        pts = [(x, y) for (x, y) in points
               if _keep(x, pf.get('x')) and _keep(y, pf.get('y'))]
    if not pts:
        pts = points                  # 全被剔掉了就退回全集，别让上游崩

    out = {}
    for name, vals in (('x', [x for x, _ in pts]), ('y', [y for _, y in pts])):
        a = spec.get(name) or {}
        ov = a.get('override')
        if ov:
            out[name] = (ov['min'], ov['max'], ov['step'])
            continue
        vals = list(vals)
        cl = a.get('clamp') or {}
        if cl.get('symmetric'):
            m = max(max(abs(v) for v in vals), 1e-30) if vals else 1.0
            vals = [-m, m]
        if 'min' in cl:
            vals = [cl['min']] + vals
        if 'max' in cl:
            vals = vals + [cl['max']]
        cands = a.get('candidates') or (DEFAULT_CANDS_X if name == 'x' else DEFAULT_CANDS_Y)
        div = a.get('divisions') or (3 if name == 'x' else 2.5)
        out[name] = axis_bounds(vals, div, cands)
    return out


def _keep(v, cond):
    """样本点要不要留。cond 可以是 `'>0'` 这种单边，也可以是 `[lo, hi]` 区间。

    `[lo, hi]`（写成一个 list）是给**放大图**用的：只拿窗口里的点去定轴范围，
    两个轴就都按窗口内的数据自适应了（参考件里那张放大图就是这样）。
    """
    if not cond:
        return True
    if isinstance(cond, (list, tuple)):
        lo, hi = float(cond[0]), float(cond[1])
        return lo <= v <= hi
    cond = str(cond).strip()
    for op in ('>=', '<=', '>', '<'):
        if cond.startswith(op):
            lim = float(cond[len(op):])
            return {'>=': v >= lim, '<=': v <= lim, '>': v > lim, '<': v < lim}[op]
    raise ValueError(f'看不懂的 clip 条件: {cond!r}（支持 > >= < <= 或 [lo, hi]）')
