# -*- coding: utf-8 -*-
"""pe_tree.py —— 按计划把 Origin 项目管理器（PE）的文件夹层级搭出来

`structure:` 树里每层 folder 都要在 Origin 的 PE 里变成一个真文件夹，
工作簿和图要落进对应的文件夹里。

p6 探针实测出来的三条规矩（都踩过）：
- `pe.mkdir("A/B")` **一次就能建多级**，不用逐层 cd
- `pe_move` 认的是**短名**（`page.name$`），不是长名 → 从创建那刻就得留着短名
- 同一文件夹里两张图长名相同，Origin **不拦**（所以唯一性检查归计划阶段管）

本模块只做「挪位置」，不建表也不画图 —— 那些在 worksheet.py / plotting.py 里已经做完了。
"""
import time


def _safe_cd(op, path, log=print):
    try:
        op.pe.cd(path)
        return True
    except Exception as e:
        log(f'    [警告] pe_cd({path!r}) 失败: {e}')
        return False


def _norm(p):
    return (p or '').replace('\\', '/').strip('/')


def cur_folder(op):
    """现在人在哪个 PE 文件夹？返回**相对工程根**的路径（根 = `'/'`）；拿不准返回 None。

    ⚠ 别把路径的第一段当工程名去掉 —— `active_folder().path` 的前缀是 Origin 内部记的
      **工程位置**，写法随打开方式变：用反斜杠打开时是 `/p12_20261012/`，而用**正斜杠**
      打开（spec 里的路径就是正斜杠！）时会变成 `//Users/user/…/p12_20261012/`
      （Origin 把 `C:/Users/…` 当成了 UNC 路径）—— 2026-10-12「追加时已有 0 张表 /
      一张图都贴不上」就是这儿：前缀一变，`cd_ok` 全判 False，检查阶段以为工程是空的。
      所以一律相对 `pe.root_folder()` 算。
    """
    try:
        cur = _norm(op.pe.active_folder().path)
        root = _norm(op.pe.root_folder().path)
    except Exception:
        return None
    if cur == root:
        return '/'
    if root and cur.startswith(root + '/'):
        return cur[len(root):]
    parts = cur.split('/')                 # 兜底：拿不到根就按老办法，别整条路全废
    return '/' + '/'.join(parts[1:]) if len(parts) > 1 else '/'


def cd_ok(op, path):
    """cd 到某个文件夹，并**确认真的进去了**（用 active_folder().path 核对，不信返回值）。

    ⚠ 三条是实测出来的（2026-10-12 追加模式上踩了一整轮）：
      · `pe.cd()` 找不到路径时**不报错**，就停在原来的文件夹里 —— 于是
        `find_page()` 会从**别的文件夹**里翻出同名的页（追加时以为新组的表已经存在，
        该补的没补）；
      · 它返回的路径带**工程名**前缀，不能直接跟计划里的路径比；
      · 最阴的一条：`cd('/')` 也一样 —— **对根目录不做核实就等于没 cd**
        （旧实现里 `_norm('/') == ''` 直接 `return True`，于是 `iter_pages(op, '/')`
        读到的其实是「上一个恰好进去过的文件夹」的页）。2026-10-12 就是这样把
        **别的组的书**当成了「躺在根目录上的散页」，判断成「已存在」，
        新组的表/图一个都没建，PPT 页上贴不上图。
    """
    want = _norm(path)
    try:
        op.pe.cd(path or '/')
    except Exception:
        return False
    got = cur_folder(op)
    if got is None:
        return False                     # 位置拿不准就别当成功
    return got == ('/' + want if want else '/')


def cd_home(op, log=None):
    """把 PE 的「当前文件夹」切回**根**（并核实）。

    ⚠ 为什么非做不可：`op.new_book()` / `op.new_graph()` 新建的页会落在**当前激活的
    PE 文件夹**里 —— 那是 Origin 的全局状态。检查阶段挨个 `cd` 过一遍之后，激活文件夹
    停在最后一个，于是新书全建到别人家里去了（2026-10-12 查「一组里两个 RT」时复现）。
    """
    if cd_ok(op, '/'):
        return True
    if log:
        log(f'    [警告] cd 回根目录失败（当前在 {cur_folder(op)!r}，新页可能建到别人家里）')
    return False


def ensure_folders(op, paths, log=print):
    """把这几条路径的文件夹建出来（按长度排序，父目录先建；已存在的不管）。"""
    made = []
    for p in sorted({p for p in paths if p and p.strip('/')}, key=len):
        try:
            got = op.pe.mkdir(p, True)      # chk=True：已存在就不重复建
            made.append(got)
        except Exception as e:
            log(f'    [警告] 建文件夹 {p!r} 失败: {e}')
    return made


def build_folders(op, plan, log=print):
    """把所有需要的文件夹一次建好（按路径长度排序，父目录先建）。"""
    made = ensure_folders(op, [t.get('path') for t in plan['tables']]
                          + [g.get('path') for g in plan['graphs']], log=log)
    if made:
        log(f'    建了 {len(made)} 个文件夹')
    return made


def _short_of_page(op, page):
    """拿一个页的**短名** —— pe_move 只认短名。"""
    try:
        return page.name
    except Exception:
        return None


def move_page(op, page, path, what='', log=print):
    """把一个页挪进 `path`（按短名挪）。挪不动就**说出来**，别静默跳过。

    静默是个坑：页挪不动会留在原地（多半是工程根目录），下次「追加」在目标文件夹里
    找不到它 → 又建一份（2026-10-12 那轮重复工作簿的同类后果）。
    """
    short = _short_of_page(op, page)
    if not short:
        log(f'    [警告] 拿不到 {what or "某个页"} 的短名，挪不动它')
        return False
    try:
        op.pe.move(short, path)
        return True
    except Exception as e:
        log(f'    [警告] 挪 {what or short!r} 到 {path!r} 失败: {e}')
        return False


def apply_tree(op, plan, sheets, graphs, log=print):
    """把工作表和图挪进各自的文件夹。

    sheets: {(工作簿键): WSheet}   —— runner 建表时返回的
    graphs: {图键: GPage}          —— runner 出图时返回的
    """
    has_tree = any(t.get('path') for t in plan['tables']) or \
        any(g.get('path') for g in plan['graphs'])
    if not has_tree:
        return True

    log('    搭 Origin 项目管理器层级…')
    build_folders(op, plan, log=log)
    op.wait()

    # ---- 先把工作簿挪进去（每个工作簿键只挪一次）----
    # ⚠ 一个工作簿取**任意一张**这次新建的表来定位它 —— 别只看计划里排第一的那张：
    #   那张可能本来就有（没进 `sheets`），于是这本书**永远挪不动**、留在根目录
    #   （2026-10-12 复查发现的静默跳过）
    book_wks = {}
    for (bkey, _sname), wks in sheets.items():
        book_wks.setdefault(bkey, wks)

    done_books = set()
    for t in plan['tables']:
        p = t.get('path')
        if not p or t['book'] in done_books:
            continue
        done_books.add(t['book'])
        wks = book_wks.get(t['book'])
        if wks is None:
            continue          # 这本书这次没动它（表都是老的）→ 它本来就在该在的地方
        try:
            wb = wks.get_book()
        except Exception as e:
            log(f'    [警告] 拿不到 {t.get("lname")!r} 所属的工作簿: {e}')
            continue
        move_page(op, wb, p, what=f'工作簿 {t.get("lname")!r}', log=log)

    op.wait()

    # ---- 再把图挪进去 ----
    for g in plan['graphs']:
        p = g.get('path')
        gp = graphs.get(g['name'])
        if not p or gp is None:
            continue
        move_page(op, gp, p, what=f'图 {g["name"]!r}', log=log)

    op.wait()
    _safe_cd(op, '/')
    return True


def iter_pages(op, path, kind=''):
    """列某个文件夹里的页。**文件夹不存在就返回空**（不是「上一个文件夹里的页」）。

    ⚠ **别用 `op.graph_list()`** —— 实测：图一旦被挪进 PE 文件夹，`graph_list()`
    就返回 0 张（它只看根目录）。所以按文件夹走是唯一可靠的办法。
    """
    if not cd_ok(op, path or '/'):
        return []
    try:
        return list(op.pe.active_folder().pages(kind))
    except Exception:
        return []


def find_page(op, path, *names, kind='', log=None):
    """在某个文件夹里按长名找一个页，**任意一个候选名命中就算**。

    为什么要多个候选（p6 实测）：Origin 把页挪进文件夹后，会**把文件夹路径写进图的长名**
    —— 图名从 `80K IV` 变成 `/1 1 8 I …/ch1 23V/80K IV`；而工作簿的长名不变。
    所以按 (文件夹, 长名) 找的时候，两种写法都得认。

    另外长名必须显式设过（见 plotting.ensure_lname）：`new_graph(lname='RT')`
    这种没空格的名字会被 Origin 当短名，长名留空。

    `log`：读不出长名的页会**被跳过**（= 我们看不见它），后果是可能当成「不存在」
    又建一份。传了 log 就说一句 —— 不传也别骗自己，只是这条路上没人听。
    """
    want = {n for n in names if n}
    for p in iter_pages(op, path, kind):
        try:
            ln = p.lname
        except Exception as e:
            if log:
                log(f'    [警告] {path} 里有个 {type(p).__name__} 读不出长名，'
                    f'找重名时会漏掉它（可能被当成不存在又建一份）: {e}')
            continue
        if ln in want:
            return p
    return None


def folder_paths(plan):
    """计划里出现过的所有 PE 文件夹路径（去重、父目录在前）"""
    paths = set()
    for t in plan['tables']:
        paths.add(t.get('path') or '/')
    for g in plan['graphs']:
        paths.add(g.get('path') or '/')
    return sorted(paths, key=lambda p: (len(p), p))


def dump_tree(op, plan, log=print, indent='      '):
    """按计划的文件夹路径把实际内容打出来，给人对 `典型结构.png` 用。

    不用 `graph_list()`（它看不见文件夹里的图），而是走计划里已知的路径。
    """
    log(f'{indent}--- Origin 项目管理器 ---')
    rows = []
    for p in folder_paths(plan):
        pages = iter_pages(op, p)
        if not pages:
            rows.append((p, '（空）', ''))
            continue
        for pg in pages:
            ln = ''
            try:
                ln = pg.lname
            except Exception:
                pass
            rows.append((p, type(pg).__name__, f'{ln!r} (short={pg.name!r})'))
    for p, kind, name in rows:
        log(f'{indent}  {p:<44} {kind:<6} {name}')
    return rows
