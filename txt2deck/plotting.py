# -*- coding: utf-8 -*-
"""plotting.py —— 出图

`apply_font` 的 LabTalk 序列与 `build_graph` 的 legend / 轴范围写法都从
iv2origin.py L190-234 搬来。**字体那几行是经 Wingdings 隔离实验验证过的唯一有效路径**
（见项目记忆 origin-auto），别改成对象属性袋。
"""


def apply_font(op, gp, font='Arial'):
    """图上所有文字换字体。

    原脚本用 `win -a {name}` 切换窗口；这里改用 GPage.activate() —— 图名里带空格和
    中文，`win -a` 不做引号处理会踩坑，activate() 没这个问题，效果等价。
    ⚠ 一次设完一个窗口再换下一个图（下面每个图都重新调一次）。
    """
    gp.activate()
    for o in ('xb', 'yl', 'xt', 'yr', 'legend'):
        op.lt_exec(f'{o}.font = font({font});')
    op.lt_exec(f'layer.x.label.font = font({font});')
    op.lt_exec(f'layer.y.label.font = font({font});')


def ensure_lname(gp, name, op, log=print):
    """把长名**显式**设成 name。

    ⚠ 坑（p6 探针实测）：`op.new_graph(lname=X)` 只在 X **不是合法短名**时才把 X 当长名。
    X 里没有空格时（比如 `RT`、`IV@T`），Origin 会把它当**短名**，长名留空；
    再来一张同名就静默变成 `RT1`。我们的老流程之所以没踩到，纯粹因为图名 `80K ch1 4c` 带空格。
    新结构里的图名恰恰是无空格的模板名，正中雷区 —— 所以创建后必须补这一刀。
    """
    if not name:
        return
    try:
        cur = gp.lname
    except Exception:
        cur = None
    if cur == name:
        return
    try:
        gp.set_str('longname', name)
    except Exception:
        try:
            gp.lt_exec(f'page.longname$ = "{name}";')
        except Exception as e:
            log(f'    [警告] 设长名失败 ({name!r}): {e}')


def build_graph(op, g, wks, bounds, font='Arial', log=print, in_folder=False):
    """按图计划建一张图。

    g:      spec.build_plan 里的一张图（name / template / series / axis）
    wks:    这张图绑定的工作表
    bounds: {'x': (lo,hi,step), 'y': (lo,hi,step)} —— 由 charts.resolve_axis 算出
    """
    # ⚠ 新图会落在 **PE 当前激活的文件夹**里 —— 动手前先切回根（2026-10-12 踩过：
    #   追加模式下检查阶段刚挨个 cd 过，激活文件夹停在别处，新图就长到人家文件夹里去了）
    from . import pe_tree
    if in_folder and g.get('path'):
        if not pe_tree.cd_ok(op, g['path']):
            raise RuntimeError(f'无法进入图的目标文件夹：{g["path"]}')
    else:
        pe_tree.cd_home(op, log=log)
    # ⚠ Origin 的**窗口名**要用 lname（文件夹内可见的短名，如 `80 K`），
    #   **不能**用 g['name'] —— 那是「文件夹路径 + 名字」的内部全局键，
    #   拿它当窗口名就会在图里看到 `/2 1 8 I …/ch1 34V/80K IV` 这种整条路径。
    #   （曾这么错过；实测 Origin 自己并不会给长名加路径。）
    win_name = g.get('lname') or g['name']
    gp = op.new_graph(lname=win_name, template=g['template'])
    if gp is None:
        # 模板名找不到（比如配方 key 和 .otpu 文件名对不上）时 new_graph 会返回 None，
        # 不拦的话后面就是一堆「NoneType 没有某某属性」，看不出根因。
        raise RuntimeError(
            f'建图失败：找不到 Origin 模板 {g["template"]!r}（图 {g["name"]!r}）。'
            f'检查 templates.yaml 里那条配方的 otpu: 写对没有')
    ensure_lname(gp, win_name, op, log=log)
    gl = gp[0]

    # Origin graph templates can contain their own data plots. Adding the
    # recipe's plots on top does not reliably replace those placeholders (the
    # IV@T template, for example, keeps all four PN/NP mirror curves). Reuse
    # matching template plots to preserve their styling, remove every extra,
    # and fall back to rebuilding the layer when the template does not expose
    # a complete, identifiable set.
    plots = _bind_recipe_series(gl, wks, g, log=log)
    for i, s in enumerate(g['series']):
        symbol = s.get('symbol') or {}
        if symbol:
            try:
                plots[i].symbol_kind = int(symbol.get('kind', 2))
                plots[i].symbol_interior = int(symbol.get('interior', 2))
                plots[i].symbol_size = float(symbol.get('size', 6))
            except Exception as e:
                log(f'    [警告] {g["name"]} 设散点样式失败 plot{i+1}: {e}')
        if s.get('color') is None:
            continue
        try:
            plots[i].set_cmd(f'-c {s["color"]}')
        except Exception as e:
            log(f'    [警告] {g["name"]} 设色失败 plot{i+1}: {e}')

    gl.rescale()
    (xb, xe, xs), (yb, ye, ys) = bounds['x'], bounds['y']
    try:
        gl.set_xlim(xb, xe, xs)
    except Exception as e:
        log(f'    [警告] {g["name"]} set_xlim: {e}')
    try:
        gl.set_ylim(yb, ye, ys)
    except Exception as e:
        log(f'    [警告] {g["name"]} set_ylim: {e}')
    apply_labels(op, g, gp, font, log)
    return gp


def _bind_recipe_series(gl, wks, g, log=print):
    """Make the plotted curves match the recipe exactly.

    Origin's built-in graph templates may arrive with data plots already
    attached. Rebind matching Y columns in place so their line styling remains
    intact; remove non-recipe curves. If the template curves cannot be mapped
    unambiguously, clear the layer and add only the explicitly requested
    series.
    """
    series = list(g.get('series') or [])
    existing = list(gl.plot_list())
    selected = []
    used = set()
    for s in series:
        want = str(s.get('yletter') or '').upper()
        matches = []
        for p in existing:
            if id(p) in used:
                continue
            try:
                source = str(p.name).rsplit('_', 1)[-1].upper()
            except Exception:
                source = ''
            if source == want:
                matches.append(p)
        if len(matches) != 1:
            selected = []
            break
        selected.append(matches[0])
        used.add(id(matches[0]))

    def index(letter):
        value = 0
        for char in letter:
            value = value * 26 + ord(char.upper()) - ord('A') + 1
        return value - 1

    if series and len(selected) == len(series):
        keep = {id(p) for p in selected}
        for p in existing:
            if id(p) not in keep:
                gl.remove_plot(p)
        for p, s in zip(selected, series):
            p.change_data(wks, x=s['xletter'], y=s['yletter'])
        log(f'    模板曲线已按配方筛为 {len(series)} 条（保留模板样式）')
        return list(gl.plot_list())

    for p in reversed(existing):
        gl.remove_plot(p)
    created = []
    for s in series:
        plot = gl.add_plot(wks, index(s['yletter']), index(s['xletter']),
                           type=s.get('type', '?'))
        if plot is None:
            raise RuntimeError(f'Failed to bind plot {s["xletter"]}/{s["yletter"]}')
        created.append(plot)
    actual = list(gl.plot_list())
    if len(actual) != len(series):
        raise RuntimeError(f'图 {g.get("name", "")} 实际曲线数 {len(actual)}，'
                           f'配方要求 {len(series)}')
    return actual


def apply_labels(op, g, gp, font='Arial', log=print):
    """Apply the same labels to newly built and isolated validation graphs."""
    gl = gp[0]
    # Templates can preserve their visual style while using explicit physical
    # axis titles from the recipe (e.g. IV axes in mA and mV).
    for axis, title in (g.get('axis_titles') or {}).items():
        try:
            gl.axis(axis).title = title
            obj = gl.label('xb' if axis == 'x' else 'yl')
            if obj is not None:
                obj.show = True
        except Exception as e:
            log(f'    [警告] {g["name"]} 设置 {axis} 轴标题失败: {e}')
    if not g.get('template') and g['series']:
        columns={c['name']:c for c in g['table']['columns']}
        first=g['series'][0]
        for axis,colname in [('x',first['x']),('y',first['y'])]:
            column=columns[colname]
            title=column.get('long') or column['name']
            if column.get('unit'):
                title += f' ({column["unit"]})'
            gl.axis(axis).title=title
            obj=gl.label('xb' if axis=='x' else 'yl')
            if obj is not None:
                obj.show=True

    # 图例文字：\l(n) 是「第 n 条曲线的符号」转义，与 Origin 自带图例格式一致
    text = '\n'.join(f'\\l({i+1}) {s["legend"]}' for i, s in enumerate(g['series']))
    if gl.label('legend') is None and gl.label('Legend') is None:
        gl.lt_exec('legendupdate update:=0;')
    for objname in ('legend', 'Legend'):      # ← 不同模板里名字大小写不一，两个都试
        try:
            gl.label(objname).text = text
            break
        except Exception:
            pass

    # 图上标注（Tc onset/zero 那两行）—— 覆盖模板里写死的旧数。
    # 对象名是模板里的文本对象名（RT 那张叫 Text）；名字不对就报一句，不静默。
    for ann in (g.get('annotations') or []):
        try:
            obj=gl.label(ann['obj'])
            if obj is None and not ann['text']:
                continue  # Origin drops empty labels when saving/reopening.
            obj.text = ann['text']
        except Exception as e:
            log(f'    [警告] {g["name"]} 写标注失败（模板里没有 {ann["obj"]!r} 这个文本对象）: {e}')

    apply_font(op, gp, font)
    if not g.get('template'):
        # Hidden default titles retain stale positions; leave a scale-relative
        # margin so tick labels and newly visible titles cannot overlap.
        op.lt_exec('yl.x = layer.x.from - (layer.x.to-layer.x.from)*0.14; '
                   'yl.y = (layer.y.from+layer.y.to)/2; '
                   'xb.x = (layer.x.from+layer.x.to)/2; '
                   'xb.y = layer.y.from - (layer.y.to-layer.y.from)*0.14;')
    if len(g['series'])>6:
        op.lt_exec('legend.fsize = 11; legend.x = layer.x.from + legend.dx/2; legend.y = layer.y.to - legend.dy/2;')
    if g.get('legend_position') == 'upper_right':
        op.lt_exec('legend.x = layer.x.to - legend.dx/2; legend.y = layer.y.to - legend.dy/2;')


def export_figs(gp, png_path, emf_path=None, png_width=900, log=print):
    if png_path:
        gp.save_fig(png_path, type='png', width=png_width)
    if emf_path:
        gp.save_fig(emf_path, type='emf')
