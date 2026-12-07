# -*- coding: utf-8 -*-
"""worksheet.py —— 在 Origin 里建工作簿

约定与原脚本（iv2origin.py L139-177）一致：
- **有 labtalk 的列不写值**，只 `set_formula` —— 让 Origin 自己算，
  这样用户在 Origin 里能看见公式、能手改（这是整个工具的设计前提之一）；
- 没有 labtalk 的列直接把 Python 侧的镜像值写进去。
于是「镜像」与「Origin 实际算出来的」天然是一对可以互相对拍的独立实现。
"""


def apply_operations(wks, columns):
    """Run explicitly declared native Origin analyses after input columns exist."""
    by_name={col['name']: i+1 for i,col in enumerate(columns)}
    for col in columns:
        action=col.get('origin_operation')
        if not action:
            continue
        if action.get('name')!='differentiate':
            raise ValueError('unsupported Origin operation')
        x,y,ox,oy=(by_name[action[key]] for key in ('x','y','output_x','output_y'))
        smooth=int(action.get('smooth',0));poly=int(action.get('poly',2));npts=int(action.get('npts',21))
        if smooth not in (0,1) or poly!=2 or npts<5 or npts%2!=1:
            raise ValueError('supported differentiate: order=1, poly=2, odd npts>=5')
        # Do not leave Python mirror values in the output: a failed X-Function
        # must not appear to pass the independent numerical check.
        wks.from_list(oy-1,[None]*len(col['values']))
        target=wks.lt_range(False)
        wks.lt_exec(f'differentiate iy:={target}!({x},{y}) order:=1 smooth:={smooth} poly:={poly} npts:={npts} oy:={target}!({ox},{oy});')


def write_columns(wks, columns):
    """Write raw columns in blocks and batch ordinary labels and formulas.

    col(n)[O]$ is the same formula assignment used by originpro.set_formula's
    LabTalk implementation. Values are still computed by Origin, never filled
    with the Python mirror. Labels containing markup use the native setters.
    """
    commands, native_columns = [], {}
    i = 0
    while i < len(columns):
        if columns[i]['labtalk']:
            i += 1
            continue
        start, rows = i, len(columns[i]['values'])
        block = []
        # Keep unequal-length merged sweeps in separate blocks.
        while (i < len(columns) and not columns[i]['labtalk']
               and len(columns[i]['values']) == rows):
            block.append(columns[i]['values'])
            i += 1
        wks.from_list2(block, row=0, col=start)
    for i, c in enumerate(columns):
        for key, label, setter in [('long', 'L', 'SetLongName'),
                                    ('unit', 'U', 'SetUnits'),
                                    ('comment', 'C', 'SetComments')]:
            if not c.get(key):
                continue
            value = str(c[key])
            if any(char in value for char in ('"', '\\', '\r', '\n')):
                # Preserve markup, quotes and multiline labels through the
                # native SDK rather than interpreting them as LabTalk syntax.
                if i not in native_columns:
                    native_columns[i] = wks.obj[i]
                getattr(native_columns[i], setter)(value)
            else:
                commands.append(f'col({i+1})[{label}]$="{value}";')
        if c['labtalk']:
            commands.append(f'col({i+1})[O]$={c["labtalk"]};')
    if commands:
        wks.lt_exec('\n'.join(commands))


def make_books(op, tables, log=print):
    """按表计划建工作簿。返回 {(book, sheet): WSheet}

    同一 book 名下的多张表放进同一个工作簿（第一张复用默认空表，语义同原 new_iter）。
    """
    from . import pe_tree
    pe_tree.cd_home(op, log=log)     # ⚠ 新建的页会落在**当前激活的文件夹**里 —— 见 make_missing
    pe_tree.ensure_folders(op, [t.get('path') for t in tables], log=log)
    books = {}
    sheets = {}
    for t in tables:
        from .diagnostics import checkpoint
        checkpoint()
        # t['book'] 是内部键（结构树里带上了文件夹路径，保证唯一）；
        # Origin 里显示的工作簿名用 t['lname']（文件夹内可以重名，那正是树想要的效果）
        bkey, sname = t['book'], t['sheet']
        bname = t.get('lname') or bkey
        if bkey not in books:
            if not pe_tree.cd_ok(op, t.get('path') or '/'):
                raise RuntimeError(f'无法进入工作簿目标文件夹：{t.get("path")}')
            wb = op.new_book('w', bname)
            # ⚠ 跟图一样的坑：`op.new_book('w', 'IV')` 这种**没有空格**的名字会被 Origin
            #   当成**短名**，长名留空 —— 项目管理器里就显示成 Book1 而不是 IV。
            #   （有空格的名字如 'ch1 data' 才会当长名。）
            from .plotting import ensure_lname
            ensure_lname(wb, bname, op, log=log)
            books[bkey] = wb
            first = True
        else:
            wb = books[bkey]
            first = False

        if first:
            wks = list(wb)[0]
        else:
            wks = wb.add_sheet(sname)
        wks.name = sname

        wks.cols = len(t['columns'])
        write_columns(wks, t['columns'])
        apply_operations(wks,t['columns'])
        # ⚠ 必须以 (工作簿, 表) 为键：一个工作簿装多份数据的表，只用工作簿键的话
        #   每轮都会被后一张表覆盖，自检就会拿错表去对（这里被数值自检抓到过）
        sheets[(bkey, sname)] = wks

        nf = sum(1 for c in t['columns'] if c['labtalk'])
        where = f'{t["path"]}{bname}' if t.get('path') else bname
        log(f'    {where} / {sname}: {len(t["columns"])} 列（{nf} 列带公式）')

    return sheets


def recalc(op):
    """让 Origin 把所有公式算完再往下走"""
    op.wait()


def make_missing(op, tables, found_books, log=print):
    """**只补缺的表**（增量那套用）：工作簿已经在就 `add_sheet`，不在才新建。

    `found_books` = {book 键: 那个工作簿对象 or None}（append.origin_checklist 给的）。
    已存在的表**一个都不碰** —— 用户在 Origin 里改过的列长名/公式得原样留着。

    ⚠ 两处要命的细节（2026-10-12 用户报「一组里出现两个 RT 工作簿」时查出来的）：
      1. **自己新建的书要记回字典**：一本 `<模板> original data` 装好几张表，
         `found_books` 里那个键在检查时是 None（书当时还不存在）—— 不记的话每张表都新建一本，
         一本变两本、三本（就是用户看到的那两个重复工作簿）。
      2. **新建的页会落在「当前激活的 PE 文件夹」里**（Origin 的全局状态，不是根目录！）。
         追加模式下 `origin_checklist` 刚挨个 `cd` 过一遍，激活文件夹停在最后一个 —— 于是新书
         全建到别人家里去了。所以调用方（`append.fill_origin`）**动手前先把 cd 回根目录**。
    """
    from .plotting import ensure_lname
    from . import pe_tree
    pe_tree.cd_home(op, log=log)           # 同理：先把「当前文件夹」切回根，别建到别人家里
    out = {}
    books = dict(found_books)              # 本地副本：新建的书要记回来
    for t in tables:
        bkey, sname = t['book'], t['sheet']
        bname = t.get('lname') or bkey
        wb = books.get(bkey)
        if wb is None:
            wb = op.new_book('w', bname)
            ensure_lname(wb, bname, op, log=log)
            books[bkey] = wb
            wks = list(wb)[0]                  # 新工作簿自带的空表，语义同 make_books
        else:
            wks = wb.add_sheet(sname)
        wks.name = sname
        wks.cols = len(t['columns'])
        from .diagnostics import checkpoint
        checkpoint()
        write_columns(wks, t['columns'])
        apply_operations(wks,t['columns'])
        out[(bkey, sname)] = wks
        nf = sum(1 for c in t['columns'] if c['labtalk'])
        where = f'{t["path"]}{bname}' if t.get('path') else bname
        log(f'    ＋ {where} / {sname}: {len(t["columns"])} 列（{nf} 列带公式）')
    return out
