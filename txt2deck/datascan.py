# -*- coding: utf-8 -*-
"""datascan.py —— 认「跟 Origin 同构」的数据文件夹

用户和同学把数据存成跟 Origin 工程一样（2026-10-12 对完口径定的）。形状：

    <数据根>/
      1 8 I ch1 23V ch2 45V/          ← 组；名字就是引擎拼组名的那套
        RT 10K-120K.txt               ← **散放**的文件：不自动分配（留在面板里手工勾）
      1 8 I ch1 24V ch2 67V/
        2. IV@T/                      ← 模板文件夹 "<序号>. <模板名>"，序号 = 实验步骤号
          IV 80K.txt  IV 100K.txt …
        RT 120K-10K.txt
      18I ch1 2 3V ch2 4 5V/          ← 老的写法也认（拼不出序号就交给面板）
        1.IV@T/
          IV 100K-2.txt

这个模块**不碰 Origin、也不碰界面** —— 引擎和界面都用它，两边才不会各认各的。
"""
import os
import re
from pathlib import Path

# 数据文件的扩展名（界面扫盘也用它）
DATA_EXTS = ('.txt', '.dat', '.csv', '.tsv')

# 产物目录：扫数据时要跳过（那里放的是我们生成的图）
_SKIP_DIRS = ('out', 'png', 'emf', 'output')

# 组名：必须有 ch1，ch2 可选（单通道测量的真实目录就是这样命名）。
# ⚠ 通道值允许**带空格**（老写法 `18I ch1 2 3V ch2 4 5V` 里 `2 3V` 是两个词），
#   所以用 .+? 而不是 \S+ —— 用 \S+ 的话这种文件夹整个认不出来（被静默跳过，踩过）。
_GROUP_RE = re.compile(r'^(?P<head>.*?)\s*ch1\s*(?P<v1>.+?)(?:\s*ch2\s*(?P<v2>.+?))?\s*$',
                       re.IGNORECASE)
# 模板文件夹：`2. IV@T` / `1.IV@T` / `3 RT` 都能认（只看开头的序号）
_TPL_RE = re.compile(r'^\s*(\d+)\s*\.?\s*(.+?)\s*$')


def parse_group_name(name):
    """组文件夹名 → ({i, i_pins, ch1_v, ch2_v}, 警告 or None)；认不出返回 (None, 原因)。

    `ch1` 前面的**整串**就是「电流」（`1 8 I ch1 23V ch2 45V` → i_pins='1 8 I'），
    **序号由面板按组序编**：用户 Origin 工程里的组名是 `1. 1 8 I ch1 23V ch2 45V`
    （`序号. ` 是引擎拼出来的前缀），磁盘上的文件夹名里没有它。
    """
    m = _GROUP_RE.match(str(name).strip())
    if not m:
        return None, f'{name!r} 里找不到「ch1 …」，认不出是组'
    head = m.group('head').split()
    v1, v2 = m.group('v1'), m.group('v2')
    if not head:
        return None, f'{name!r} 里 ch1 前面什么都没有，认不出电流/引脚'
    return {'i': '', 'i_pins': ' '.join(head), 'ch1_v': v1,
            'ch2_v': (v2.strip() if v2 else '')}, None


def file_temp(path, reg, cache=None):
    """只读温度那一列，给个平均值 —— 用来给模板文件夹里的数据**排序**。

    参考件里 IV@T 那页的图序是 120/100/80/60 K（温度降序），而按文件名排是
    100/120/60/80。读一列很便宜（不用整表解析）。认不出档案/没有温度列 → None。
    """
    prof_name = detect_file_profile(path, reg, cache)
    loc = (((reg or {}).get('inputs') or {}).get(prof_name) or {}).get('columns', {}).get('temp')
    if not loc or 'header' not in loc:
        return None
    try:
        with open(path, encoding='utf-8', errors='replace') as f:
            head = [h.strip() for h in f.readline().rstrip('\n').rstrip('\r').split('\t')]
            if loc['header'] not in head:
                return None
            idx = head.index(loc['header'])
            vals = []
            for ln in f:
                cells = ln.rstrip('\n').rstrip('\r').split('\t')
                if idx < len(cells):
                    try:
                        vals.append(float(cells[idx]))
                    except ValueError:
                        pass
        return sum(vals) / len(vals) if vals else None
    except OSError:
        return None


def template_names(reg):
    """已知的模板名：登记表里的 + User Files 里扫到的 .otpu"""
    from . import templates as tmod
    names = set((reg or {}).get('templates') or {})
    names |= set(tmod.available_otpu((reg or {}).get('otpu_dir'), reg))
    return names


def parse_template_dir(name, known):
    """`2. IV@T` → (2, 'IV@T')；认不出模板返回 (None, None)。

    先拿**整个名字**当模板名试（有的模板自己带点，比如 `5.95K@deg`），
    再按开头的序号拆。
    """
    s = str(name).strip()
    if s in known:
        return None, s                     # 整名就是模板名（没有序号）
    m = _TPL_RE.match(s)
    if m and m.group(2) in known:
        return int(m.group(1)), m.group(2)
    # IV variants often carry a measurement-stage suffix that is absent from
    # templates.yaml (for example ``4. IV@warm up``). Keep the source name as
    # the archive key; the GUI/spec writer supplies an IV-family recipe alias.
    if m and m.group(2).lower().startswith('iv@'):
        return int(m.group(1)), m.group(2)
    if s.lower().startswith('iv@'):
        return None, s
    return None, None


def stem_label(stem, known):
    """文件名 → 标签：把开头的模板名前缀剥掉（`IV 80K` → `80K`，`RT 10K-120K` → `10K-120K`）。

    剥的是**已知模板名**，不是写死的 'IV ' —— 数据里现在有 RT 了。
    """
    for t in sorted(known, key=len, reverse=True):
        if t and stem.lower().startswith(t.lower()):
            rest = stem[len(t):].lstrip(' -_')
            if rest:
                return rest
    return stem


def is_test(stem):
    """Test/restart records are unchecked by default.

    LabVIEW users also save variants such as ``IV 80K test-2``; checking only
    the exact trailing word let those files collide with the formal ``80K``
    graph name and made a newly recognised group fail during planning.
    """
    return bool(re.search(r'(?:^|[\s_-])test(?:[\s_-]|\d|$)',
                          stem.strip(), re.IGNORECASE))


def roles_for_channel(reg, tname, ch):
    """这个模板在某一个通道上要读哪些 **role**。

    ⚠ 注意 `reads` 里的 `{v}` 是**列 role**（`ch1_v`），不是通道实例的显示标签
    （`23V`）—— 引擎里 `v` 那个键是给人看的名字（拼文件夹用），`role` 才是数据列。
    所以这里**自己造一个 ctx** 把 v/role/r 都指到 role 名上，别拿实例的 ctx 去展。
    """
    from . import spec as sm
    from . import templates as tmod
    try:
        rec = tmod.resolved(tname, reg)
    except KeyError:
        return set()          # 没登记的模板没有 reads —— 由引擎在构建时点名报错
    ctx = sm.Ctx({'ch': ch, 'v': f'ch{ch}_v', 'role': f'ch{ch}_v', 'r': f'ch{ch}_R'})
    return {sm.expand(r, ctx) for r in (rec.get('reads') or [])}


def template_roles(reg, tname, n_ch=2):
    """一个模板要读哪些 role（所有通道的并集）。

    例：RT 的 reads `[temp, current, "{v}", "{r}"]` → {temp, current, ch1_v, ch1_R,
    ch2_v, ch2_R}。`reads:` 以前只是给人看的说明，现在拿它**挡放错的数据**。
    """
    out = set()
    for ch in range(1, n_ch + 1):
        out |= roles_for_channel(reg, tname, ch)
    return out


def needs_mirror(reg, tname):
    """这个模板的列里用了 `{half}` / fwd/rev 吗 —— 用了就必须是**折返扫描**的数据"""
    from . import templates as tmod
    try:
        rec = tmod.resolved(tname, reg)
    except KeyError:
        return False          # 没登记的模板：不猜，交给引擎报错
    txt = repr(rec.get('columns') or [])
    return '{half}' in txt or 'rev(' in txt or 'fwd(' in txt


def profile_fits(reg, prof_name, tname, n_ch=2):
    """这个档案的数据能喂给这个模板吗？

    两条（2026-10-12 加的，因为新数据里 IV 和 RT 混在一个 run 里）：
      · 模板要的 role 档案里得**都有** —— 否则 8 列的 IV 文件会被塞给 RT（要 ch1_R）
      · 模板用 `{half}` 的话，数据必须是折返扫描 —— 否则 11 列的 RT（温度扫）会被
        塞给 IV 配方，画出一条跟 IV 毫不相干的曲线（这个以前真能勾上，很危险）
    档案认不出来（None）就不拦，交给用户判断。
    """
    prof = ((reg or {}).get('inputs') or {}).get(prof_name)
    if not prof:
        return True
    have = set((prof.get('columns') or {}).keys())
    if not have:
        return True
    if not template_roles(reg, tname, n_ch) <= have:
        return False
    if needs_mirror(reg, tname) and (prof.get('sweep') or {}).get('kind') != 'mirror':
        return False
    return True


def detect_file_profile(path, reg, cache=None):
    """读表头认档案（认不出返回 None）。cache 是 {表头元组: 档案名}，同一批文件共用。"""
    from . import dataio
    try:
        with open(path, encoding='utf-8', errors='replace') as f:
            head = f.readline().rstrip('\n').rstrip('\r')
    except OSError:
        return None
    cols = tuple(c.strip() for c in head.split('\t'))
    if cache is not None and cols in cache:
        return cache[cols]
    name = dataio.detect_profile(list(cols), reg)
    if cache is not None:
        cache[cols] = name
    return name


def _list_data_files(folder):
    """一个文件夹里的数据文件（不递归），按名字排序"""
    try:
        names = sorted(os.listdir(folder))
    except OSError:
        return []
    return [os.path.join(folder, n) for n in names
            if n.lower().endswith(DATA_EXTS) and os.path.isfile(os.path.join(folder, n))]


def _subdirs(folder):
    try:
        names = sorted(os.listdir(folder))
    except OSError:
        return []
    return [os.path.join(folder, n) for n in names
            if os.path.isdir(os.path.join(folder, n))
            and not n.lower().startswith(_SKIP_DIRS) and not n.startswith('.')]


def _cycle_archive_sources(group_folder):
    """Thermal-cycle files, keyed by their shared IV recipe alias."""
    root = Path(group_folder)
    out = {}

    def add(alias, archive_path, paths):
        paths = sorted(str(p) for p in paths if p.is_file())
        if paths:
            out[alias] = {'archive_path': archive_path, 'files': paths}

    before = root / '0. cycle0'
    add('IV@T before', '0. before/1. IV@T', (before / '1. IV@T').glob('*.txt')
        if (before / '1. IV@T').is_dir() else [])
    add('IV@T before warm up', '0. before/2. IV@T warm up',
        (before / '2. IV@T warm up').glob('*.txt')
        if (before / '2. IV@T warm up').is_dir() else [])
    for p in root.iterdir() if root.is_dir() else []:
        if p.is_file():
            m = re.match(r'([1-4])\s*\.\s*cycle\1\b.*\.txt$', p.name, re.I)
            if m:
                n = int(m.group(1))
                add(f'IV@T cycle {n} warm up', f'{n}. {n} cycle warm up', [p])
        elif p.is_dir():
            m = re.match(r'([56])\s*\.\s*cycle\1\b', p.name, re.I)
            if m:
                n = int(m.group(1))
                paths = p.rglob('*.txt') if n == 6 else p.glob('*.txt')
                add(f'IV@T cycle {n} warm up', f'{n}. {n} cycle warm up', paths)
    return out


def scan(root, reg):
    """扫一个数据根目录 → 认出组 / 模板文件夹 / 散放文件。

    返回：
      {
        'root':  绝对路径,
        'kind':  'groups'（认出了组）| 'single_group'（指的就是一个组文件夹）| 'flat'（没结构）,
        'groups': [
          {'folder': …, 'name': …, 'fields': {i,i_pins,ch1_v,ch2_v},
           'templates': [{'name': 'IV@T', 'index': 2, 'dir': …, 'files': [path, …]}],
           'loose':   [path, …],            # 散放在组文件夹里的（不自动分配）
           'warn':    [str, …]}
        ],
        'files':  [{path, rel, group(索引 or None), template(or None),
                    is_test, profile, label}],
        'warn':   [str, …],
        'known':  {模板名…},
      }
    """
    known = template_names(reg)
    cache = {}
    out = {'root': os.path.abspath(root) if root else '', 'kind': 'flat',
           'groups': [], 'files': [], 'warn': [], 'skipped': [], 'known': known}
    if not root or not os.path.isdir(root):
        return out

    def files_of(folder, group_idx, tname):
        got = []
        for p in _list_data_files(folder):
            stem = os.path.splitext(os.path.basename(p))[0]
            rec = {'path': p, 'rel': os.path.relpath(p, out['root']),
                   'group': group_idx, 'template': tname,
                   'is_test': is_test(stem),
                   'profile': detect_file_profile(p, reg, cache),
                   'label': stem_label(stem, known),
                   'temp': file_temp(p, reg, cache)}
            got.append(rec)
        # **按温度降序**排（120/100/80/60 K）—— 图序和页序都跟着它。
        # 没有温度列的（认不出档案的、别的格式的）排在最后，保持文件名序。
        got.sort(key=lambda r: (r['temp'] is None, -(r['temp'] or 0)))
        for rec in got:
            out['files'].append(rec)
        return got

    def scan_group(folder, idx):
        fields, warn = parse_group_name(os.path.basename(folder.rstrip('\\/')))
        g = {'folder': folder, 'name': os.path.basename(folder.rstrip('\\/')),
             'fields': fields or {}, 'templates': [], 'loose': [], 'warn': []}
        if warn:
            g['warn'].append(warn)
        cycle_archives = _cycle_archive_sources(folder)
        cycle_by_path = {p: alias for alias, rec in cycle_archives.items()
                         for p in rec['files'] if os.path.dirname(p) == folder}
        root_records = files_of(folder, idx, None)
        for rec in root_records:          # 散放的：不认领（热循环文件除外）
            alias = cycle_by_path.get(rec['path'])
            if alias:
                rec['template'] = alias
            else:
                g['loose'].append(rec['path'])
        for d in _subdirs(folder):
            if os.path.abspath(d) == os.path.abspath(os.path.join(folder, '0. cycle0')):
                continue
            cycle_dir_alias = next((alias for alias, rec in cycle_archives.items()
                                    if any(os.path.commonpath([os.path.abspath(d), os.path.abspath(p)])
                                           == os.path.abspath(d) for p in rec['files'])), None)
            if cycle_dir_alias:
                continue
            tname_idx, tname = parse_template_dir(os.path.basename(d), known)
            if tname is None:
                n = len(_list_data_files(d))
                if n:
                    g['warn'].append(f'{os.path.basename(d)!r} 不像模板文件夹'
                                     f'（名字对不上任何模板），里面的 {n} 个文件没自动分配')
                    for p in _list_data_files(d):
                        rec = {'path': p, 'rel': os.path.relpath(p, out['root']),
                               'group': idx, 'template': None,
                               'is_test': is_test(os.path.splitext(os.path.basename(p))[0]),
                               'profile': detect_file_profile(p, reg, cache),
                               'label': stem_label(os.path.splitext(os.path.basename(p))[0], known)}
                        out['files'].append(rec)
                        g['loose'].append(p)
                continue
            got = files_of(d, idx, tname)
            g['templates'].append({'name': tname, 'index': tname_idx, 'dir': d,
                                   'files': [r['path'] for r in got]})
        for alias, rec in cycle_archives.items():
            paths = rec['files']
            if any(os.path.dirname(p) == folder for p in paths):
                # Root files were already read above; keep their group records,
                # but replace the loose archive marker with the IV category.
                pass
            else:
                for p in paths:
                    stem = os.path.splitext(os.path.basename(p))[0]
                    item = {'path': p, 'rel': os.path.relpath(p, out['root']),
                            'group': idx, 'template': alias,
                            'is_test': is_test(stem),
                            'profile': detect_file_profile(p, reg, cache),
                            'label': stem_label(stem, known),
                            'temp': file_temp(p, reg, cache)}
                    out['files'].append(item)
            g['templates'].append({'name': alias, 'index': None,
                                   'dir': rec['archive_path'], 'archive_path': rec['archive_path'],
                                   'files': paths})
        return g

    # 根目录自己就是个组文件夹？（只想跑一个组时就是这么指的）
    fields, _ = parse_group_name(os.path.basename(out['root'].rstrip('\\/')))
    if fields:
        out['kind'] = 'single_group'
        out['groups'] = [scan_group(out['root'], 0)]
        return out

    # 根目录里直接放的文件：既不属于哪个组、也不属于哪个模板 —— 但要**看得见**
    # （不然文件扔错地方就悄没声地不见了）
    files_of(out['root'], None, None)

    # 根目录下每个子文件夹的去留都记一句 —— 以前是**静默丢弃**，
    # 结果「明明有 3 个组、界面上只认出 2 个」这种问题查不出来
    for nm in sorted(os.listdir(out['root'])):
        p = os.path.join(out['root'], nm)
        if not os.path.isdir(p) or nm.startswith('.'):
            continue
        if nm.lower().startswith(_SKIP_DIRS):
            out['skipped'].append(f'{nm!r}：名字以 out/png/emf/output 开头，当成产物目录跳过')
        elif parse_group_name(nm)[0] is None:
            n = len(_list_data_files(p))
            out['skipped'].append(f'{nm!r}：名字里没有「ch1 …」，不像组文件夹'
                                  + (f'（里面 {n} 个数据文件没算进来）' if n else '（里面没有数据文件）'))
        else:
            out['skipped'].append(f'{nm!r}：认得，是组')
    for d in _subdirs(out['root']):
        if parse_group_name(os.path.basename(d))[0]:
            out['groups'].append(scan_group(d, len(out['groups'])))
    if out['groups']:
        out['kind'] = 'groups'
    return out


def assignments(result):
    """扫描结果 → {(组序号, 模板名): [数据集 path]} —— 界面拿它填默认勾选。

    只认**模板文件夹**里的文件（2026-10-12 用户的决定）：散放的、以及放在
    认不出的子文件夹里的，都不自动分配，留在面板里手工勾。
    """
    out = {}
    for gi, g in enumerate(result.get('groups') or []):
        for t in g.get('templates') or []:
            out[(gi, t['name'])] = list(t['files'])
    return out
