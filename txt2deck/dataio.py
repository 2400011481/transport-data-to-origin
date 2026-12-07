# -*- coding: utf-8 -*-
"""dataio.py —— 读 text 数据（格式全由 spec 声明，没有任何硬编码的列）

上游契约：pyppms 的 `tasks/iv.py` 写出的 txt 与本模块要读的格式逐字符同构；
`RTHpos` 用同一套 8 列表头。所以只要 spec 里的表头名对得上，换数据不用改代码。
"""
import os
import math


def read_table_ex(path, fmt):
    """读一张 text 表，返回 (header, cols, info)。

    fmt: {sep: '\\t', header_rows: 1, encoding: 'utf-8', skip_rows: 0}
    cols 按**列序**；info = {segments: N}。

    ⚠ test 文件（`IV 60K test.txt`）是**分段重启**的：正文里每隔一段就再夹一行表头。
    这类行在这里被跳过，`segments` 记下分了几段（1 = 正常文件），日志里据此说一句。
    """
    sep = fmt.get('sep', '\t')
    header_rows = int(fmt.get('header_rows', 1))
    encoding = fmt.get('encoding', 'utf-8')
    skip_rows = int(fmt.get('skip_rows', 0))

    with open(path, encoding=encoding) as f:
        # 连行号一起留着：出错时要能指到「第几行」
        lines = [(no, ln.rstrip('\n').rstrip('\r'))
                 for no, ln in enumerate(f, 1) if ln.strip()]

    if skip_rows:
        lines = lines[skip_rows:]
    if len(lines) < header_rows + 1:
        raise ValueError(f'{path}: 只有 {len(lines)} 行，读不出表头和数据')

    header = [h.strip() for h in lines[header_rows - 1][1].split(sep)]

    body = []
    segments = 1
    segment_ids = []
    for no, ln in lines[header_rows:]:
        cells = [c.strip() for c in ln.split(sep)]
        if cells == header:                 # 正文里的重复表头 = 又重启了一段
            segments += 1
            continue
        body.append((no, cells))
        segment_ids.append(segments)

    ncol = len(header)
    cols = [[] for _ in range(ncol)]
    for no, cells in body:
        for c in range(ncol):
            if c >= len(cells):
                cols[c].append(None)
                continue
            cell = cells[c].strip()
            if not cell:
                cols[c].append(None)
                continue
            try:
                value = float(cell)
                cols[c].append(value if math.isfinite(value) else None)
            except ValueError:
                hint = '（像是重复的表头行 —— test 文件的分段重启？）' if cell == header[c] else ''
                raise ValueError(
                    f'{path} 第 {no} 行第 {c + 1} 列（{header[c]}）不是数：{cell!r}{hint}')
    return header, cols, {'segments': segments, 'source_lines': [no for no, _ in body],
                          'segment_ids': segment_ids}


def read_table(path, fmt):
    """读一张 text 表 → (header, cols)。细节见 read_table_ex。"""
    header, cols, _ = read_table_ex(path, fmt)
    return header, cols


def profile_of(name, reg):
    """按名字取一个输入档案（templates.yaml 的 inputs:）；取不到就点名报错。"""
    profs = (reg or {}).get('inputs') or {}
    if name not in profs:
        raise KeyError(f'认不出输入档案 {name!r}；已登记的有: {sorted(profs)}')
    return profs[name]


def _loc_matches(loc, have, ncol):
    """档案里的一个列定位，在这份表头里对得上吗"""
    if not isinstance(loc, dict):
        return False
    if 'index' in loc:
        return 0 <= int(loc['index']) < ncol
    return loc.get('header') in have


def detect_profile(header, reg):
    """拿表头去档案里认，返回档案名 or None。

    ⚠ 规则别再放回「只看 match」：`bscco8` 的 match 是 11 列 RT 表头的**真子集**，
    只看 match 的话 RT 文件会被认成 8 列（2026-10-12 修的就是这个）。
    现在是「表头必须含有该档案**映射的每一列**」，命中多个取**映射列最多**的。
    """
    have = set(header)
    best, best_n = None, -1
    for name, prof in ((reg or {}).get('inputs') or {}).items():
        need = prof.get('match') or []
        if not need or not all(n in have for n in need):
            continue
        cols = prof.get('columns') or {}
        if any(not _loc_matches(loc, have, len(header)) for loc in cols.values()):
            continue
        if len(cols) > best_n:          # 映射列多的赢（8 列 vs 11 列不会互相误判）
            best, best_n = name, len(cols)
    return best


def find_col(header, locator):
    """按 {header: 'name'} 或 {index: N} 定位列序号（从 0 起）"""
    if 'index' in locator:
        i = int(locator['index'])
        if not 0 <= i < len(header):
            raise ValueError(f'列序号 {i} 超范围（共 {len(header)} 列）')
        return i
    name = locator.get('header')
    if name is None:
        raise ValueError(f'列定位必须写 header: 或 index:，收到 {locator!r}')
    if name not in header:
        raise ValueError(
            f'找不到表头 {name!r}；实际表头是 {header}\n'
            f'  （如果数据格式变了，改 spec 的 input.columns 或 input.format）')
    return header.index(name)


def build_dataset(ds, input_spec, defaults, reg=None, _source_cache=None):
    """把一个 dataset 条目读成内存对象。

    ds:       {id, file, label?, profile?, ...}
    defaults: dataset_defaults（label / temp / sweep 的规则）
    reg:      模板登记表 —— ds 里写了 `profile:` 时要靠它查档案（不写就不用传）

    `profile:` 指向 templates.yaml 的 `inputs:` 里的一段，作用域**只是这一个数据集**：
    这样一个 run 里能同时装 8 列的 IV 和 11 列的 RT（不写 profile 就还是全局 input:）。

    返回 dict，除原始字段外还有：
      path, stem, label, temp, n, half, roles{role: [float,...]}, segments
    """
    path = ds['file']
    if not os.path.isfile(path):
        raise FileNotFoundError(f'dataset {ds.get("id")!r} 的文件不存在: {path}')

    if ds.get('profile'):
        prof = profile_of(ds['profile'], reg)
        input_spec = dict(input_spec, columns=prof.get('columns') or {},
                          format=prof.get('format') or input_spec.get('format', {}))
        # 折返/温度这些规则也允许档案自己覆盖（RT 是温度扫，必须写 none，不能按折返切半）
        defaults = dict(defaults)
        for k in ('sweep', 'temp'):
            if prof.get(k):
                defaults[k] = prof[k]

    fmt = input_spec.get('format', {})
    # Cache only for this build_all call: no stale data across user runs.
    # Row ranges are views of one physical source, not separate source files.
    cache = _source_cache if _source_cache is not None else {}
    key = (os.path.normcase(os.path.abspath(path)), tuple(sorted(fmt.items())))
    if key not in cache:
        header, cols, info = read_table_ex(path, fmt)
        try:
            from .labview import inspect_file
            report = inspect_file(path, encoding=fmt.get('encoding', 'utf-8'),
                                  sep=fmt.get('sep', '\t'))
        except Exception as exc:
            report = {'path': os.path.abspath(path), 'inspection_error': str(exc)}
        cache[key] = (header, cols, info, report)
    header, cols, source_info, source_report = cache[key]
    info = dict(source_info)
    if ds.get('line_range'):
        lo, hi = ds['line_range']
        indices = [i for i, no in enumerate(info['source_lines']) if lo <= no <= hi]
        if not indices:
            raise ValueError(f'{path}: line_range {lo}..{hi} has no data')
        cols = [[col[i] for i in indices] for col in cols]
        info['source_lines'] = [info['source_lines'][i] for i in indices]
        info['segment_ids'] = [info['segment_ids'][i] for i in indices]

    roles = {}
    for role, locator in (input_spec.get('columns') or {}).items():
        roles[role] = cols[find_col(header, locator)]

    n = len(cols[0]) if cols else 0
    stem = os.path.splitext(os.path.basename(path))[0]

    # label：ds 自己写了就用，否则按 defaults 从文件名推
    label = ds.get('label')
    if label is None:
        rule = (defaults.get('label') or {})
        if rule.get('from') == 'stem':
            label = stem
            pre = rule.get('strip_prefix')
            if pre and label.startswith(pre):
                label = label[len(pre):]
        else:
            label = stem

    # 折半点
    sweep = (defaults.get('sweep') or {})
    kind = ds.get('sweep', {}).get('kind') if isinstance(ds.get('sweep'), dict) else None
    kind = kind or sweep.get('kind', 'mirror')
    half = (n - 1) // 2 if kind == 'mirror' else 0

    # 平均温度
    temp_rule = (defaults.get('temp') or {})
    temp = None
    if temp_rule.get('mean_of'):
        arr = [v for v in roles.get(temp_rule['mean_of'], []) if v is not None]
        if arr:
            temp = sum(arr) / len(arr)

    # 温度走向：降温 / 升温（RT 那种一本里放降温+升温的，靠它排序和写曲线注释）
    # 判据是**数据自己**的首末温度，不看文件名 —— 文件名会写 `10K-120K`、`120K-10K`，
    # 也可能像 `300K-2K` 那样根本没扫到底。变化小于 0.5 K 的（IV@T 这种定温的）不算走向。
    t_first = t_last = None
    trend = ''
    arr = [v for v in roles.get((temp_rule or {}).get('mean_of') or '', []) if v is not None]
    if arr:
        t_first, t_last = arr[0], arr[-1]
        if abs(float(t_last) - float(t_first)) >= 0.5:
            trend = 'cool down' if t_first > t_last else 'warm up'

    out = dict(ds)
    # Keep a compact, immutable provenance record with every dataset.  The
    # inspector is intentionally tolerant; build_dataset still enforces the
    # spec's declared columns below, while this record makes later audits able
    # to identify the exact source bytes and physical rows used.
    source_report = dict(source_report)
    if ds.get('generated_by') == 'txt2deck.hall':
        source_report['profile'] = ds.get('profile')
        source_report['warnings'] = []
    from .analysis import conditions
    metadata = conditions(ds, roles)
    analysis = ds.get('analysis') or {}
    if analysis:
        if analysis.get('kind') != 'resistance_at_current':
            raise ValueError(f'unknown analysis kind {analysis.get("kind")!r}')
        if 'current_a' not in analysis or 'direction' not in analysis:
            raise ValueError('IV-to-Rtheta requires explicit current_a and direction')
        if 'angle_deg' not in metadata:
            raise ValueError('IV-to-Rtheta requires explicit or filename angle_deg')
        from .analysis import resistance_at_current
        voltage_role = analysis.get('voltage_role', 'voltage')
        resistance = resistance_at_current(roles['current'], roles[voltage_role],
            float(analysis['current_a']), analysis['direction'],
            roles.get(analysis['offset_role']) if analysis.get('offset_role') else None)
        roles['angle'] = [metadata['angle_deg']]
        roles['resistance'] = [resistance]
    source_label = ds.get('source_label') or stem
    source_label += (f' L{ds["line_range"][0]}-{ds["line_range"][1]}'
                     if ds.get('line_range') else '')
    out.update(path=path, stem=stem, source_label=source_label, label=label, temp=temp, n=n, half=half,
               roles=roles, header=header, sweep_kind=kind,
               t_first=t_first, t_last=t_last, trend=trend,
               segments=info.get('segments', 1), _fmt=fmt, _raw_cols=cols,
               source_lines=info['source_lines'], conditions=metadata,
               source=dict(sha256=source_report.get('sha256'),
                           header=source_report.get('header', header),
                           columns=source_report.get('columns', len(header)),
                           profile=source_report.get('profile'),
                           warnings=source_report.get('warnings', []),
                           source_lines=info['source_lines'],
                           line_range=ds.get('line_range')))
    return out


def build_all(spec, reg=None):
    """读 spec 里所有 dataset，返回按声明顺序的列表（**顺序有意义**：决定页序和四宫格顺序）"""
    input_spec = spec.get('input') or {}
    defaults = spec.get('dataset_defaults') or {}
    source_cache = {}
    return [build_dataset(ds, input_spec, defaults, reg, source_cache)
            for ds in (spec.get('datasets') or [])]
