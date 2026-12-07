# -*- coding: utf-8 -*-
"""compute.py —— 纯 Python 列表达式（spec 里 `py:` 那半边）

这是工具里**唯一的"语言"，故意做到最小**：约 15 个列表运算辅助函数，
没有 numpy 依赖（origin-auto 的 venv 里也没有 numpy），161 行数据纯列表足够快。

求值顺序就是 spec 里 columns 的书写顺序 —— 后面的列可以引用前面任何一列，
也可以引用 input 的 role，所以**不需要依赖图、不需要拓扑排序**。
"""
import math


def _unary(a, fn):
    return [None if x is None else fn(x) for x in a]


def _binary(a, b, fn):
    if len(a) != len(b):
        raise ValueError('elementwise operands have different lengths')
    return [None if x is None or y is None else fn(x,y) for x,y in zip(a,b)]

# 辅助函数表。`half` 相关的（fwd/rev/index）在 build_env 里按 dataset 绑定。
_BASE = {
    # 逐元素
    'scale': lambda a, k: _unary(a, lambda x: x*k),
    'neg': lambda a: _unary(a, lambda x: -x),
    'abs_': lambda a: _unary(a, abs),
    'add': lambda a, b: _binary(a,b,lambda x,y:x+y),
    'sub': lambda a, b: _binary(a,b,lambda x,y:x-y),
    'mul': lambda a, b: _binary(a,b,lambda x,y:x*y),
    'div': lambda a, b: _binary(a,b,lambda x,y:x/y),
    # 除零安全的除法：分母为 0 的那一行给 None（Origin 里对应「缺失值 --」）。
    # 算 R=V/I 这类量时必然遇到 I=0，用这个而不是 div。
    'safediv': lambda a, b: _binary(a,b,lambda x,y:x/y if y else None),
    # 标量
    'mean': lambda a: sum(a) / len(a),
    'const': lambda v, n: [v] * n,
    'maxof': lambda a: max(a),
    'minof': lambda a: min(a),
    # 单位换算糖（比 scale(a,1e-3) 好读）
    'mA_to_A': lambda a: [x * 1e-3 for x in a],
    'A_to_mA': lambda a: [x * 1e3 for x in a],
    'V_to_uV': lambda a: [x * 1e6 for x in a],
    'V_to_mV': lambda a: [x * 1e3 for x in a],
    'elapsed_ms': lambda a: [None if x is None or not a or a[0] is None else (x-a[0])/1000 for x in a],
}


def build_env(roles, half, cols=None):
    """构造一个 dataset 的求值环境。

    roles: {role_name: [float,...]}  —— input 里声明的列
    half:  往返扫描的折半点（单程时可为 0）
    cols:  {列名: [float,...]}      —— 已经算好的列（求值时逐列累加）
    """
    env = dict(roles)
    env.update(cols or {})
    env.update(_BASE)
    from .analysis import origin_derivative, sg_derivative
    env.update(origin_derivative=origin_derivative, sg_derivative=sg_derivative)
    env['half'] = half
    env['n'] = max((len(v) for v in roles.values()), default=0)

    def fwd(a):
        """前向半程：a[0 .. half]"""
        return a[:half + 1]

    def rev(a):
        """后向半程：镜像 LabTalk 的 a[i+half]。n=2h+1 时即 a[half .. 2h]"""
        return a[half:]

    def index(a, k):
        """行移位：结果[i] = a[i+k]，镜像 LabTalk 的 C[i+k]"""
        return a[k:]

    def d_dx(y, x, k=1):
        """中心差分 dy/dx：结果[i] = (y[i+k]-y[i-k]) / (x[i+k]-x[i-k])，两端留空。"""
        n = min(len(y), len(x))
        out = [None] * n
        for i in range(k, n - k):
            if None in (y[i + k], y[i - k], x[i + k], x[i - k]):
                continue
            dx = x[i + k] - x[i - k]
            if dx:
                out[i] = (y[i + k] - y[i - k]) / dx
        return out

    env.update(fwd=fwd, rev=rev, index=index, d_dx=d_dx,
               sqrt=math.sqrt, log=math.log)
    return env


def eval_col(expr, env):
    """求一条 py: 表达式。禁用内建，避免 spec 里误写任意代码。"""
    try:
        val = eval(expr, {'__builtins__': {}}, env)  # noqa: S307 - spec 是可信输入
    except Exception as e:
        raise ValueError(f'py 表达式求值失败: {expr!r} -> {type(e).__name__}: {e}') from e
    if isinstance(val, (int, float)):
        # 允许常量列（不常见，但别炸）
        n = env.get('n') or 1
        return [float(val)] * n
    # None / NaN 表示「缺失」，原样带下去（Origin 侧是空的，校验时跳过）
    out = []
    for v in val:
        if v is None:
            out.append(None)
            continue
        v = float(v)
        out.append(None if v != v else v)      # v != v 即 NaN
    return out
