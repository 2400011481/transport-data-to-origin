# -*- coding: utf-8 -*-
"""append.py —— **一边测一边整理**：往已有的工程 / PPT 里「只加不改」

日常动线是「今天测了三个组，先出一版；明天又测一组，再补进去」。全量重跑会把
用户手工调过的样式推平（他会在 Origin 里改线宽、挪图例、改轴），所以这条路必须做到：

  1. 只补**缺的**（没见过的文件夹/工作簿/表/图/页），已存在的一律不碰；
  2. 动手前先备份（`.bak-<时间戳>`），**备份失败就中止** —— 绝不裸改用户的文件；
  3. 先列清单再动手：日志里能看见「新增什么、跳过什么」，`--dry-run` 只列不动。

认「有没有」的办法（都靠计划里的名字，不靠 Origin 的短名）：
  · 工作簿 = (PE 文件夹, 工作簿长名)；表 = (工作簿, 表名)
  · 图     = (PE 文件夹, 图长名)
  · PPT 页 = 页上的**图键集合**（写在该页的**备注**里，见 deck.page_marker）
"""
import os
import re
import shutil
import time


def renumber_hint(op, g, log=print):
    """组序号对不上时点一句。

    面板上的 `i` 是**按扫描顺序现编的**：在已有组中间插一个新文件夹，后面的组会整体
    往后挤一位（`3. …34V…` 变 `4. …34V…`）—— 这时追加会把同一组再建一份。
    这里就找一找「同样的图、别的组号」存不存在，存在就说明是在重编号。
    """
    from . import pe_tree
    path = g.get('path') or '/'
    m = re.match(r'^/(\d+)\.\s', path)
    if not m:
        return False
    for n in range(1, 13):
        if n == int(m.group(1)):
            continue
        cand = '/' + str(n) + path[len('/' + m.group(1)):]
        try:
            gp = pe_tree.find_page(op, cand, g['name'], g.get('lname'), kind='g', log=log)
        except Exception:
            gp = None
        if gp is not None:
            log(f'    [注意] 同一张图在工程里是 `{cand}`，这次要建的是 `{path}`。')
            log('           组序号是面板按扫描顺序编的 —— 在中间插了新组，后面的组会整体')
            log('           往后挤一位，追加就会**把同一组再建一份**。要么让新组排到最后，')
            log('           要么先手工把工程里的文件夹改名。')
            return True
    return False


def backup(path, log=print):
    """拷一份 `<名字>.bak-<时间戳>` 到同目录。返回备份路径；失败抛异常（调用方中止）。"""
    if not path or not os.path.exists(path):
        return None
    stamp = time.strftime('%Y%m%d-%H%M%S')
    dst = f'{path}.bak-{stamp}'
    n = 1
    while os.path.exists(dst):                 # 同一秒里跑两次也不覆盖上一份
        dst = f'{path}.bak-{stamp}-{n}'
        n += 1
    shutil.copy2(path, dst)
    if not os.path.exists(dst) or os.path.getsize(dst) != os.path.getsize(path):
        raise OSError(f'备份不完整：{dst}')
    log(f'    备份 → {os.path.basename(dst)}（{os.path.getsize(dst)} bytes）')
    return dst


# ------------------------------------------------------------------ Origin 侧

def origin_checklist(op, plan, log=None):
    """在**已经打开的工程**里点名。返回 dict(missing_folders/tables/graphs, found, skipped)

    `missing_tables` 是表计划里缺的那些（整本都没有的 + 表缺的都用它表示，
    补的时候按 `found_books` 区分是新建还是 add_sheet）。
    """
    from . import pe_tree
    out = {'missing_tables': [], 'missing_graphs': [], 'found_tables': [],
           'found_graphs': [], 'found_books': {}, 'folders': set(), 'strays': []}
    for t in plan['tables']:
        p = t.get('path') or '/'
        out['folders'].add(p)
        wb = pe_tree.find_page(op, p, t.get('lname'), t.get('book'), kind='w', log=log)
        if wb is None and p != '/':
            # 上次跑到一半被杀 / 挪动失败 → 书可能还在**工程根目录**上躺着。
            # 认出来（而不是又建一本）并记一笔，等会儿把它挪回该去的地方 —— 自愈。
            stray = pe_tree.find_page(op, '/', t.get('lname'), t.get('book'), kind='w', log=log)
            if stray is not None:
                out['strays'].append(('w', stray, p, t.get('lname')))
                if log:
                    log(f'    [提示] {t.get("lname")!r} 躺在工程根目录上（上次没挪完？）'
                        f'—— 这次把它挪回 {p}')
                wb = stray
        out['found_books'][t['book']] = wb
        wks = None
        if wb is not None:
            for s in wb:
                try:
                    if s.name == t['sheet'] or s.lname == t['sheet']:
                        wks = s
                        break
                except Exception:
                    pass
        if wks is None:
            out['missing_tables'].append(t)
        else:
            out['found_tables'].append(t)
    for g in plan['graphs']:
        p = g.get('path') or '/'
        out['folders'].add(p)
        if g.get('deck_only'):
            continue                    # 只进 PPT 的图：工程里本来就没有，也不该有
        gp = pe_tree.find_page(op, p, g['name'], g.get('lname'), kind='g', log=log)
        if gp is None and p != '/':
            stray = pe_tree.find_page(op, '/', g['name'], g.get('lname'), kind='g', log=log)
            if stray is not None:
                out['strays'].append(('g', stray, p, g['name']))
                if log:
                    log(f'    [提示] 图 {g["name"]!r} 躺在工程根目录上（上次没挪完？）'
                        f'—— 这次把它挪回 {p}')
                gp = stray
        if gp is None and not out.get('_hinted'):
            if renumber_hint(op, g, log=log if log else (lambda *a: None)):
                out['_hinted'] = True          # 提一次就够，别每个图都刷一遍
        (out['found_graphs'] if gp is not None else out['missing_graphs']).append(g)
    if log:
        log(f'    已有：{len(out["found_tables"])} 张表 / {len(out["found_graphs"])} 张图')
        log(f'    缺  ：{len(out["missing_tables"])} 张表 / {len(out["missing_graphs"])} 张图')
        for t in out['missing_tables']:
            log(f'      ＋ 表 {t["path"]}{t.get("lname")} / {t["sheet"]}')
        for g in out['missing_graphs']:
            log(f'      ＋ 图 {g["path"]}{g["name"].split("/")[-1]}')
        for t in out['found_tables'][:3]:
            log(f'      ·  跳过表 {t["path"]}{t.get("lname")} / {t["sheet"]}（已有）')
        if len(out['found_tables']) > 3:
            log(f'      ·  … 另外 {len(out["found_tables"]) - 3} 张表跳过')
    return out


def fill_origin(op, plan, chk, log=print, graphs=None, png_t=None, png_width=900):
    """把清单里**缺的**补进当前工程。返回新加的 {图名: GPage}（并写进 graphs）"""
    from . import worksheet, pe_tree, charts, plotting
    from . import spec as specmod
    graphs = graphs if graphs is not None else {}
    strays = chk.get('strays') or []

    if not chk['missing_tables'] and not chk['missing_graphs']:
        if not strays:
            log('    工程里什么都不缺 —— 没有要新增的（已有的一个都没碰）')
            return graphs
        # 内容不缺、但有页躺在工程根目录上（上次跑到一半：建了没挪完）——
        # 光挪回该在的文件夹就行。**不能直接 return**：PPT 那半是按文件夹找图的，
        # 留在根目录上 = 这页贴不上图（2026-10-12 踩到，p12 抓到）。
        log(f'    内容不缺，但有 {len(strays)} 个页躺在工程根目录上 —— 挪回各自文件夹')
        pe_tree.ensure_folders(op, [p for _k, _pg, p, _n in strays], log=log)
        op.wait()
        pe_tree.cd_home(op, log=log)
        for _kind, page, target, name in strays:
            pe_tree.move_page(op, page, target, what=f'{name!r}（从根目录）', log=log)
        op.wait()
        return graphs

    sub = {'tables': chk['missing_tables'], 'graphs': chk['missing_graphs']}
    pe_tree.build_folders(op, sub, log=log)          # mkdir(chk=True)：已存在就不动
    # 散页要回的目标文件夹也得在（它们不属于「缺的那些」，build_folders 不会建）
    if strays:
        pe_tree.ensure_folders(op, [p for _k, _pg, p, _n in strays], log=log)
    op.wait()

    # ⚠ **新建的页会落在「当前激活的 PE 文件夹」里** —— 而 `origin_checklist` 刚挨个 cd 过一遍，
    #   激活文件夹停在最后一个。不先 cd 回根目录的话，新书/新图会建到别人家里去
    #   （用户报的「一组里两个 RT 工作簿」就是这么来的；2026-10-12 复现确认）。
    pe_tree.cd_home(op, log=log)

    sheets = worksheet.make_missing(op, chk['missing_tables'],
                                    chk['found_books'], log=log)
    worksheet.recalc(op)
    log('    新表建好了，开始数值自检…')
    if chk['missing_tables']:
        problems = verify_tables(plan, sheets, log=log)
        if problems:
            log('!! 新增的表数值自检没过：')
            for p in problems[:20]:
                log('   ', p)
            return None

    for g in chk['missing_graphs']:
        wks = sheets.get((g['book'], g['sheet']))
        if wks is None:
            # 表**本来就有**（上次追加只补了一半、或者图当时没建成）→ 去工程里捞它。
            # 别只看新建的那几只，不然「缺图不缺表」这种情况会整张图跳过。
            from . import runner as _runner
            t = next((x for x in plan['tables']
                      if x['book'] == g['book'] and x['sheet'] == g['sheet']), None)
            wks = _runner.find_wks(op, t, log=log) if t else None
        if wks is None:
            log(f'    [警告] 图 {g["name"]!r} 的表找不到，跳过')
            continue
        bounds = charts.resolve_axis(g['axis'], specmod.graph_points(g))
        gp = plotting.build_graph(op, g, wks, bounds, font=g['font'], log=log)
        graphs[g['name']] = gp
        log(f'    ＋ 图 {g["name"]}')
        png = specmod.output_path_for(png_t, g['name']) if png_t else None
        if png:
            os.makedirs(os.path.dirname(png), exist_ok=True)
            plotting.export_figs(gp, png, None, png_width=png_width, log=log)

    # ⚠ 挪文件夹要**在图也建好之后**做：apply_tree 只挪它拿到的那些对象
    #   （以前先挪表后建图、且没再调一次，新图就留在工程根目录上了 —— 2026-10-12 踩到）
    log('    挪进对应文件夹…')
    pe_tree.apply_tree(op, sub, sheets, graphs, log=log)
    # 上次没挪完、还躺在工程根目录上的页：这次顺手挪回去（自愈）
    for _kind, page, target, name in strays:
        pe_tree.move_page(op, page, target, what=f'{name!r}（从根目录）', log=log)
    if strays:
        op.wait()
    log('    挪好了')
    log('    等 Origin 算完…')
    op.wait()
    log('    好了')
    return graphs


def dup_check(op, plan, log=print):
    """点名：同一个 PE 文件夹里**出现两个同名页**就是出问题了 —— 大声报出来。

    为什么要有这道自检：2026-10-12 用户报「一组里出现两个 RT 工作簿」，
    根因（新建的书落在当前激活的文件夹里 + 一本多表的书被重复新建）当场不好看出来，
    但**重复这件事本身**一眼就能查。追加完顺手扫一遍，别等用户打开 Origin 才发现。
    返回 [(文件夹, 页类型, 长名, 个数)]。
    """
    from . import pe_tree
    problems = []
    paths = sorted({(t.get('path') or '/') for t in plan['tables']} |
                   {(g.get('path') or '/') for g in plan['graphs']}, key=len)
    for p in paths:
        cnt = {}
        for pg in pe_tree.iter_pages(op, p):
            try:
                key = (type(pg).__name__, pg.lname)
            except Exception:
                continue
            cnt[key] = cnt.get(key, 0) + 1
        for (kind, lname), n in sorted(cnt.items()):
            if n > 1:
                problems.append((p, kind, lname, n))
    if problems and log:
        log('!! 这个工程里有**重名页**（同一个文件夹里两张同名窗口）——')
        for p, kind, lname, n in problems:
            log(f'     {p}  {kind} {lname!r} × {n}')
        log('   多半是「新建的页落在别的文件夹里」+「一本多表的书被重复新建」这一对老毛病，'
            '把工程删掉重跑一次即可；老工程也能用 `--append` 让新内容补进去。')
    return problems


def verify_tables(plan, sheets, log=print):
    """只对**新加的表**跑数值自检（老表不重算、也别拿老值去比）"""
    from . import verify
    sub = dict(plan)
    sub['tables'] = [t for t in plan['tables'] if (t['book'], t['sheet']) in sheets]
    return verify.check_cells(sub, sheets, log=log)
