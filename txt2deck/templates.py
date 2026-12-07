# -*- coding: utf-8 -*-
"""templates.py —— 模板登记表：一个 .otpu 模板「算什么、画什么」

用户会一个个登记模板，所以这里的每件事都要**好加**：
`templates.yaml` 里一段 = 一个模板，字段沿用 job spec 自己的词汇。

本模块负责三件容易出错的事，都在这儿一次做对：

1. **列名 → Origin 列字母的翻译**。配方里 x/y 和 labtalk 一律写**列名**
   （`labtalk: "I_C[i+{half}]"`），由这里按该工作簿**最终的列序**换成字母。
   写死字母的话，同一个工作簿挂两个模板时列序一变就全错 —— 这是不写死的原因。
2. **并集去重**：一个工作簿挂 N 个模板，列取并集；同名但定义不同 → 报错。
3. **目录枚举**：界面下拉框要列 `User Files\\*.otpu`，并标出哪些还没登记。
"""
import os
import re

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_PATH = os.path.join(HERE, 'templates.yaml')


# ------------------------------------------------------------------ 载入

def _fix_bool_keys(node):
    """YAML 1.1 把**裸写**的 `on:` 当布尔真（`off`/`yes`/`no` 同理）→ 键变成 True。

    配方里的 `on:`（用第几份数据）因此一直没被读到 —— 只是凡是用到的地方都正好
    写的是默认值 1，所以没露馅。这里统一把 `True` 键翻回 `'on'`
    （以后写 `"on":` 加引号也行，但老 spec 得能照跑）。
    """
    if isinstance(node, dict):
        for k in [k for k in node if k is True or k is False]:
            name = 'on' if k is True else 'off'
            if name not in node:
                node[name] = node.pop(k)
        for v in node.values():
            _fix_bool_keys(v)
    elif isinstance(node, list):
        for v in node:
            _fix_bool_keys(v)
    return node


def origin_info():
    """从注册表读 Origin 的信息（**不启动 Origin**）：版本 / User Files / 安装目录。

    `HKCU` 或 `HKLM\\Software\\OriginLab\\Origin <版本>` 这个键里有
    `Path` = User Files（比猜 `文档\\OriginLab` 准，也不怕 OneDrive 重定向）、
    `Executable Path` = 安装目录。没有 Origin 的机器返回 None。
    """
    try:
        import winreg
    except ImportError:
        return None
    # Recent Origin installs may register only machine-wide (HKLM). Search both
    # registry views/hives; the old HKCU-only lookup incorrectly said "not found".
    roots = ((winreg.HKEY_CURRENT_USER, 'HKCU'),
             (winreg.HKEY_LOCAL_MACHINE, 'HKLM'))
    for hive, hive_name in roots:
        for root in (r'Software\OriginLab', r'Software\Wow6432Node\OriginLab'):
            try:
                with winreg.OpenKey(hive, root) as k:
                    subs, i = [], 0
                    while True:
                        try:
                            subs.append(winreg.EnumKey(k, i))
                        except OSError:
                            break
                        i += 1
            except OSError:
                continue
            for sub in subs:
                if not sub.lower().startswith('origin'):
                    continue
                # Path / Executable Path / Build commonly live under International.
                vals = {}
                for keypath in (f'{root}\\{sub}\\International', f'{root}\\{sub}'):
                    try:
                        with winreg.OpenKey(hive, keypath) as k:
                            i = 0
                            while True:
                                try:
                                    n, v, _t = winreg.EnumValue(k, i)
                                except OSError:
                                    break
                                vals.setdefault(n.lower(), v)
                                i += 1
                    except OSError:
                        continue
                exe_dir = vals.get('executable path') or ''
                user_files = vals.get('path') or ''
                # Some installations leave the OriginLab version key present but
                # omit its path values. Windows still has the authoritative COM
                # server registration, so use that before declaring Origin missing.
                if not exe_dir:
                    try:
                        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT,
                                            r'Origin.ApplicationSI\\CLSID') as k:
                            clsid = winreg.QueryValueEx(k, '')[0]
                        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT,
                                            rf'CLSID\\{clsid}\\LocalServer32') as k:
                            server = winreg.QueryValueEx(k, '')[0].strip().strip('"')
                        if os.path.isfile(server):
                            exe_dir = os.path.dirname(server)
                    except OSError:
                        pass
                if not user_files:
                    home = os.path.expanduser('~')
                    for candidate in (os.path.join(home, 'Documents', 'OriginLab', 'User Files'),
                                      os.path.join(home, 'OneDrive', 'Documents', 'OriginLab', 'User Files')):
                        if os.path.isdir(candidate):
                            user_files = candidate
                            break
                return dict(key=sub, ver=sub.split()[-1],
                            user_files=user_files,
                            exe_dir=exe_dir,
                            build=vals.get('build'),
                            reg_key=f'{hive_name}\\{root}\\{sub}')
    return None


def default_user_files():
    """Origin 的**每用户**模板目录。

    ⚠ 这是换机器也会对的那个位置：登记表里写死的 `otpu_dir` 只对开发机成立，
    别人机器上得自己找到（2026-10-12 打包时加的回落）。先问注册表，再猜 `文档`。
    """
    info = origin_info()
    if info and info.get('user_files') and os.path.isdir(info['user_files']):
        return info['user_files'].rstrip('\\/')
    home = os.path.expanduser('~')
    for cand in (os.path.join(home, 'Documents', 'OriginLab', 'User Files'),
                 os.path.join(home, 'OneDrive', 'Documents', 'OriginLab', 'User Files')):
        if os.path.isdir(cand):
            return cand
    return ''


def otpu_dir_file():
    """界面里改的模板目录记在这儿（**不写回 templates.yaml** —— 那份满是注释，
    让 PyYAML 重写一遍会把注释全冲掉）。"""
    return os.path.join(HERE, 'jobs', 'otpu_dir.txt')


def set_otpu_dir(path, log=None):
    """把界面里选的模板目录记下来（下次启动优先用它）"""
    f = otpu_dir_file()
    try:
        os.makedirs(os.path.dirname(f), exist_ok=True)
        with open(f, 'w', encoding='utf-8') as fp:
            fp.write((path or '').strip())
        return True
    except OSError as e:
        if log:
            log(f'    [提示] 记不住模板目录（{e}）—— 下次启动还得再填一次')
        return False


def saved_otpu_dir():
    try:
        with open(otpu_dir_file(), encoding='utf-8') as f:
            return f.read().strip()
    except OSError:
        return ''


def bundles_dir():
    """随包携带的 `.otpu`（`txt2deck/templates/`）—— 别人机器上没有这些模板时用得上。"""
    return os.path.join(HERE, 'templates')


def bundled_otpu():
    """随包携带的 `.otpu` 文件名清单"""
    d = bundles_dir()
    if not os.path.isdir(d):
        return []
    return sorted(f for f in os.listdir(d) if f.lower().endswith('.otpu'))


def install_bundled(otpu_dir, log=print):
    """把随包的 `.otpu` 装到 `otpu_dir`（= Origin 的 User Files）。

    **同名不覆盖**：内容一样就跳过；内容不一样先备份成 `<名>.bak-<时间戳>` 再跳过，
    并在日志里说清楚「要换成随包这份就手工删掉原件再点一次」—— 别人机器上那份
    可能是他自己改过的，不能悄悄盖掉（2026-10-12 定的）。
    返回 (装了几个, 跳过几个)。
    """
    import shutil
    import time
    src_dir = bundles_dir()
    files = bundled_otpu()
    if not files:
        log(f'!! 随包模板目录是空的：{src_dir}')
        return 0, 0
    if not otpu_dir or not os.path.isdir(otpu_dir):
        log(f'!! 目标目录不存在：{otpu_dir!r}（先在上面把「User Files」填/选对）')
        return 0, 0
    n_new = n_skip = 0
    for f in files:
        src = os.path.join(src_dir, f)
        dst = os.path.join(otpu_dir, f)
        if os.path.exists(dst):
            try:
                same = os.path.getsize(src) == os.path.getsize(dst) and \
                    open(src, 'rb').read() == open(dst, 'rb').read()
            except OSError:
                same = False
            if same:
                log(f'    = {f}（已经是同一份）')
            else:
                bak = f'{dst}.bak-{time.strftime("%Y%m%d-%H%M%S")}'
                try:
                    shutil.copy2(dst, bak)
                    log(f'    ! {f} 已存在且内容不同 → 备份成 {os.path.basename(bak)}，'
                        f'**没覆盖**（要换成随包这份就把原件删掉再点一次）')
                except OSError as e:
                    log(f'    ! {f} 已存在且内容不同，备份也失败了（{e}）—— 没动它')
            n_skip += 1
            continue
        try:
            shutil.copy2(src, dst)
            log(f'    + {f}')
            n_new += 1
        except OSError as e:
            log(f'    !! {f} 装不进去：{e}')
    log(f'    装好 {n_new} 个，跳过 {n_skip} 个（目标：{otpu_dir}）')
    return n_new, n_skip


def load(path=None):
    import yaml
    p = path or DEFAULT_PATH
    if not os.path.isfile(p):
        return {'version': 1, 'templates': {}, 'inputs': {}, 'otpu_dir': ''}
    with open(p, encoding='utf-8') as f:
        reg = _fix_bool_keys(yaml.safe_load(f) or {})
    reg.setdefault('templates', {})
    reg.setdefault('inputs', {})
    # 模板目录的优先级：**界面里存过的** > 登记表里写的（存在才算）> 自动探测。
    # 打包给别人时这是关键一步：他们机器上不可能有开发机那条路径。
    d = saved_otpu_dir() or (reg.get('otpu_dir') or '')
    if d and os.path.isdir(d):
        reg['otpu_dir'] = os.path.normpath(d)
    else:
        auto = default_user_files()
        if auto:
            if d:
                reg['_otpu_dir_fallback'] = (d, auto)
            reg['otpu_dir'] = auto
        else:
            reg['otpu_dir'] = ''
    reg['_path'] = p
    return reg


def merge(reg, spec):
    """job spec 里的 `templates:` / `inputs:` 段可以覆盖/补充同名条目 ——
    这样 spec 交给别人也能自洽（数据集写 `profile:` 时靠它把档案一起带上）"""
    out = reg
    for key in ('templates', 'inputs'):
        over = (spec or {}).get(key) or {}
        if not over:
            continue
        merged = dict(out.get(key) or {})
        merged.update(over)
        out = dict(out)
        out[key] = merged
    return out


# ------------------------------------------------------------------ .otpu 枚举

def available_otpu(otpu_dir=None, reg=None):
    """User Files 里的模板名（去掉 .otpu、去掉结尾空格），按名排序"""
    d = otpu_dir or (reg or {}).get('otpu_dir') or ''
    if not d or not os.path.isdir(d):
        return []
    names = []
    for fn in os.listdir(d):
        if fn.lower().endswith('.otpu'):
            names.append(fn[:-len('.otpu')].strip())
    return sorted(set(names))


def status(reg, otpu_dir=None):
    """[(模板名, 是否已登记)]，按名排序"""
    have = set(available_otpu(otpu_dir, reg))
    regd = set(reg.get('templates') or {})
    allnames = sorted(have | regd)
    return [(n, n in regd) for n in allnames]


def skeleton(name):
    """给一个还没登记的模板打印可粘贴的骨架（**只打印，不写文件**）"""
    return f'''  {name}:
    otpu: "{name}.otpu"
    reads: [current, "{{v}}"]        # 这个模板要读哪些 role；缺数据的模板界面会置灰
    columns:                          # 派生列；labtalk 与 py 必须算出同一个数
      - {{name: I_A, source: {{role: current}}}}
      - {{name: V_V, source: {{role: "{{v}}"}}}}
      # - {{name: R_ohm, labtalk: "V_V/I_A", py: "safediv(V_V, I_A)",
      #    long: "R", unit: "\\\\g(W)"}}
    series:                           # x/y 写**列名**（引擎会按最终列序换成字母）
      - {{x: I_A, y: V_V, color: 1, legend: "I-V"}}
    # axis:
    #   points: {{x: ">=0"}}           # 点过滤（原脚本的 positive_only）
    #   x: {{clamp: {{min: 0}}}}         # x 下界钉在 0
    font: Arial
'''


# ------------------------------------------------------------------ 列名 → 字母

def col_letter(i):
    s, i = '', i + 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def letters_for(columns):
    """[列spec] → {列名: 列字母}，按列在表里的先后"""
    return {c['name']: col_letter(i) for i, c in enumerate(columns)}


def to_labtalk(expr, letters):
    """把表达式里的**列名**换成 Origin 列字母。

    长名优先，用词边界 —— 这样 `I` 不会啃掉 `I_C`（`_` 是词字符），
    `NP_V` 也不会在 `mNP_V` 里误命中。
    没有 `{...}` 花括号的占位符（如 `{half}`）不受影响，它留给后面的 expand。
    """
    if not expr:
        return expr
    out = expr
    for name in sorted(letters, key=len, reverse=True):
        out = re.sub(r'\b' + re.escape(name) + r'\b', letters[name], out)
    return out


# ------------------------------------------------------------------ 配方

def book_columns(recipe_names, reg, ctx, log=None):
    """把 N 个模板的 columns 并成一张工作簿的列（按声明顺序，同名去重）。

    同名但定义不同 → 报错指出是哪两个模板打架。
    """
    allrec = reg.get('templates') or {}
    out, seen = [], {}
    for tname in recipe_names:
        if tname not in allrec:
            raise KeyError(f'模板 {tname!r} 还没登记。'
                           f'已登记的有: {sorted(allrec)}；'
                           f'用 `python -m txt2deck templates --new {tname}` 生成骨架')
        rec = resolved(tname, reg)
        for c in (rec.get('columns') or []):
            nm = c.get('name')
            if nm is None:
                raise ValueError(f'模板 {tname!r} 有一列没写 name')
            if nm in seen:
                if _col_key(seen[nm]) != _col_key(c):
                    raise ValueError(
                        f'列名 {nm!r} 在模板 {seen[nm]["_from"]!r} 和 {tname!r} 里定义不同，'
                        f'要么改名，要么让它们完全一致')
                continue
            cc = dict(c)
            cc['_from'] = tname
            out.append(cc)
            seen[nm] = cc
    return out


def _col_key(c):
    return (c.get('labtalk'), c.get('py'), str(c.get('source')), c.get('long'), c.get('unit'),
            str(c.get('origin_operation')), c.get('validation_halfwidth',0))


def resolved(name, reg, _seen=None):
    """取一条配方，**顺着 `extends:` 链把父配方合并进来**（子覆盖父）。

    为什么要有它：IV 家族（IV / IV@T / IV@H / IV@T highT / IV@T no Tc / IV@deg）
    工作簿列布局**完全一样**，差别只有 .otpu 和图名。写 6 份 12 列的定义既臃肿又必然漂移。
    """
    allrec = reg.get('templates') or {}
    rec = allrec.get(name)
    if rec is None:
        # The archive folder name is user-authored metadata. Unknown IV@...
        # names use the ordinary IV computation while retaining their own
        # book/folder identity in the spec.
        if str(name).strip().lower().startswith('iv@') and 'IV' in allrec:
            return dict(resolved('IV', reg, _seen))
        raise KeyError(f'模板 {name!r} 还没登记。已登记的：{sorted(allrec)}')
    parent = rec.get('extends')
    if not parent:
        return dict(rec)
    _seen = (_seen or set()) | {name}
    if parent in _seen:
        raise ValueError(f'extends 成环了：{sorted(_seen)} -> {parent}')
    if parent not in allrec:
        raise ValueError(f'模板 {name!r} 写了 extends: {parent!r}，但 {parent!r} 没登记')
    base = resolved(parent, reg, _seen)
    base.update({k: v for k, v in rec.items() if k != 'extends'})
    base['extends'] = parent
    return base


def graph_spec(recipe_name, reg):
    """取一个模板的出图部分（series / axis / font / otpu / 命名规则）"""
    rec = resolved(recipe_name, reg)
    # `otpu: ""` 是**明写「不套模板」**（用 Origin 默认图，用户那张 dR/dT 就是这样）。
    # 所以别用 `or` —— 空串是假值，会被当成「没写」退化成 `<配方名>.otpu`。
    otpu = rec['otpu'] if 'otpu' in rec else f'{recipe_name}.otpu'
    tmpl = None
    if otpu:
        tmpl = otpu[:-len('.otpu')].strip() if otpu.lower().endswith('.otpu') else otpu
    # 传给 op.new_graph(template=...) 的是**模板名**（= .otpu 文件名去掉扩展名），
    # **不是**配方的 key —— 两者可以不一样（比如 key `contact` 用的其实是 `IV.otpu`）。
    # 之前错拿了 key，Origin 找不到模板 → new_graph 返回 None → 后面一串莫名其妙的对 None 取属性。
    return dict(
        template=tmpl,
        otpu=otpu,
        merge=bool(rec.get('merge')),
        merge_sheet=rec.get('merge_sheet'),
        merge_order=rec.get('merge_order'),
        pair_validation=rec.get('pair_validation'),
        columns_per_dataset=rec.get('columns_per_dataset') or [],
        extra_graphs=rec.get('extra_graphs') or [],
        annotations=rec.get('annotations') or [],
        legend_position=rec.get('legend_position'),
        series=rec.get('series') or [],
        axis=rec.get('axis') or {},
        deck=rec.get('deck', True),
        # IV 家族的图受 spec 的 `iv_x` 控制（整条 / 只正支 / 工程整条+PPT 正支）。
        # ⚠ 配方字段必须在这里登记，引擎才收得到（README「配方的字段要登记」那条）。
        iv_family=bool(rec.get('iv_family')),
        axis_titles=rec.get('axis_titles') or {},
        font=rec.get('font', 'Arial'),
        reads=rec.get('reads') or [],
        # 命名：工作簿名 = 模板名；图名默认也是模板名。
        # 图名可用占位符，比如 IV@T 用 "{ds.temp:.0f} K" 出 `80 K`（用户工程里就是这么叫的）。
        book_name=rec.get('book_name') or '{template}',
        graph_name=rec.get('graph_name') or '{template}',
    )


def validate(reg, log=print):
    """校验每条配方。返回问题列表（空 = 通过）。不碰 Origin。"""
    problems = []
    allrec = reg.get('templates') or {}
    for tname in allrec:
        try:
            rec = resolved(tname, reg)
        except (KeyError, ValueError) as e:
            problems.append(f'{tname}: {e}')
            continue
        if not rec.get('series'):
            problems.append(f'{tname}: 没有 series，画不出图')
        # 合并型的配方把「每个数据集一组」的列写在 columns_per_dataset 里，两边都要看
        cols = [c.get('name') for c in ((rec.get('columns_per_dataset') or [])
                                        + (rec.get('columns') or []))]
        if None in cols:
            problems.append(f'{tname}: 有列没写 name')
        for col in (rec.get('columns') or []) + (rec.get('columns_per_dataset') or []):
            action = col.get('origin_operation')
            if action:
                if action.get('name') != 'differentiate':
                    problems.append(f'{tname}: unsupported origin_operation')
                for key in ('x','y','output_x','output_y'):
                    if action.get(key) not in cols:
                        problems.append(f'{tname}: origin_operation {key} references missing column')
        for s in (list(rec.get('series') or [])
                  + [s for eg in (rec.get('extra_graphs') or [])
                     for s in (eg.get('series') or [])]):
            for k in ('x', 'y'):
                if s.get(k) not in cols:
                    problems.append(f'{tname}: series 引用了本模板没定义的列 {s.get(k)!r}'
                                    f'（本模板的列: {cols}）')
    # 目录里有没有对应的 .otpu
    have = set(available_otpu(reg.get('otpu_dir'), reg))
    if have:
        for tname in allrec:
            # ⚠ 必须用 **resolved** 之后的配方：只写 `extends:` 的别名（比如
            #   `"IV@H 50Oe to -50Oe": {extends: IV@H}`）原始条目里没有 otpu，
            #   拿原始条目去查会误报「找不到 IV@H 50Oe to -50Oe.otpu」。
            try:
                rec = resolved(tname, reg)
            except (KeyError, ValueError) as e:
                problems.append(f'{tname}: {e}')
                continue
            ot = rec['otpu'] if 'otpu' in rec else f'{tname}.otpu'
            if not ot:
                continue          # 明写「不套模板」的（dR/dT 那张），没有 .otpu 要查
            base = ot[:-len('.otpu')].strip() if ot.lower().endswith('.otpu') else ot
            if base not in have:
                problems.append(f'{tname}: 找不到对应的 .otpu（{ot}）；'
                                f'目录里有 {sorted(have)}')
    return problems
